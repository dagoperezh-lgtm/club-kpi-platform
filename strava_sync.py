"""
Módulo de sincronización con Strava.

Lee la bóveda de tokens (Google Sheets), refresca el access_token cuando
está vencido, trae las actividades de la semana de un atleta y las agrupa
por disciplina (Natación / Ciclismo / Trote).

Requiere en st.secrets:
    st.secrets["STRAVA_CLIENT_SECRET"]
    st.secrets["gcp_service_account"]
    st.secrets["google_sheet_url"]
"""
import time
import requests
import streamlit as st
import pandas as pd
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo

try:
    import gspread
    from google.oauth2.service_account import Credentials
except ImportError:
    gspread = None
    Credentials = None

CLIENT_ID = "162131"
CLIENT_SECRET = st.secrets["STRAVA_CLIENT_SECRET"]
NOMBRE_HOJA_BOVEDA = "Tokens"

URL_TOKEN = "https://www.strava.com/oauth/token"
URL_ACTIVIDADES = "https://www.strava.com/api/v3/athlete/activities"

# Traduce los tipos de actividad de Strava a las 3 disciplinas del club.
# Cualquier tipo no listado aquí (Yoga, WeightTraining, Hike, etc.) se ignora.
MAPEO_TIPOS = {
    "Run": "Trote", "TrailRun": "Trote", "VirtualRun": "Trote",
    "Ride": "Ciclismo", "VirtualRide": "Ciclismo", "GravelRide": "Ciclismo",
    "MountainBikeRide": "Ciclismo", "EBikeRide": "Ciclismo", "Handcycle": "Ciclismo",
    "Swim": "Natación", "OpenWaterSwim": "Natación",
}

DISCIPLINAS = ["Natación", "Ciclismo", "Trote"]

TZ_CHILE = ZoneInfo("America/Santiago")


# -----------------------------------------------------------------------
# REINTENTOS ANTE ERRORES TRANSITORIOS DE LA API DE GOOGLE
# -----------------------------------------------------------------------
def _es_error_transitorio(excepcion):
    """Heurística simple: ¿es un error pasajero de Google (503/429/5xx) que vale la pena reintentar?"""
    texto = str(excepcion)
    return any(codigo in texto for codigo in ("503", "429", "500", "502", "504"))


def _con_reintentos(func, intentos=3, espera_base=2):
    """
    Ejecuta func() reintentando ante errores transitorios de la API de Google
    Sheets (ej. "503: The service is currently unavailable"), con espera
    creciente entre intentos. Errores que no son transitorios (permisos,
    hoja no encontrada, etc.) se relanzan de inmediato, sin reintentar.
    """
    for intento in range(1, intentos + 1):
        try:
            return func()
        except Exception as e:
            if intento == intentos or not _es_error_transitorio(e):
                raise
            time.sleep(espera_base * intento)


# -----------------------------------------------------------------------
# CÁLCULO DE LA SEMANA (lunes a domingo, hora de Chile)
# -----------------------------------------------------------------------
def semana_anterior(ahora=None):
    """
    Devuelve (lunes, domingo) de la semana calendario completa inmediatamente
    anterior a hoy, en hora de Chile. Se usa como rango por defecto: sin
    importar qué día de la semana se procese, siempre trae la semana ya
    cerrada, nunca la que está en curso.
    """
    if ahora is None:
        ahora = datetime.now(TZ_CHILE)
    lunes_actual = ahora.date() - timedelta(days=ahora.weekday())
    lunes_semana_anterior = lunes_actual - timedelta(days=7)
    domingo_semana_anterior = lunes_actual - timedelta(days=1)
    return lunes_semana_anterior, domingo_semana_anterior


def _inicio_dia_chile(fecha):
    return datetime.combine(fecha, datetime.min.time(), tzinfo=TZ_CHILE)


def _fin_dia_chile(fecha):
    return datetime.combine(fecha, datetime.max.time(), tzinfo=TZ_CHILE)


# -----------------------------------------------------------------------
# BÓVEDA (mismo mecanismo que portal_atletas.py)
# -----------------------------------------------------------------------
def get_google_client():
    if gspread is None:
        return None
    try:
        scope = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
        creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scope)
        return gspread.authorize(creds)
    except Exception as e:
        st.error(f"⚠️ Error de conexión a Google Cloud: {e}")
        return None


def obtener_hoja_boveda():
    client = get_google_client()
    if client is None:
        st.error("⚠️ No se pudo conectar a la bóveda de datos (Google Sheets).")
        return None
    doc = _con_reintentos(lambda: client.open_by_url(st.secrets["google_sheet_url"]))
    try:
        return doc.worksheet(NOMBRE_HOJA_BOVEDA)
    except gspread.exceptions.WorksheetNotFound:
        hoja = doc.add_worksheet(title=NOMBRE_HOJA_BOVEDA, rows=200, cols=4)
        hoja.append_row(["Atleta", "access_token", "refresh_token", "expires_at"])
        return hoja


def leer_atletas_boveda():
    """Devuelve (dict {nombre: {access_token, refresh_token, expires_at}}, hoja)."""
    hoja = obtener_hoja_boveda()
    if hoja is None:
        return {}, None
    registros = _con_reintentos(hoja.get_all_records)
    boveda = {}
    for fila in registros:
        nombre = fila.get("Atleta")
        if not nombre:
            continue
        boveda[nombre] = {
            "access_token": fila.get("access_token"),
            "refresh_token": fila.get("refresh_token"),
            "expires_at": int(fila.get("expires_at") or 0),
        }
    return boveda, hoja


# -----------------------------------------------------------------------
# REFRESCO DE TOKEN
# -----------------------------------------------------------------------
def refrescar_token_si_necesario(atleta_matchkey, datos_token, hoja):
    """
    Devuelve un access_token válido para el atleta. Si el guardado está
    vencido (o vence en menos de un minuto), pide uno nuevo a Strava usando
    el refresh_token y actualiza la bóveda con las llaves nuevas.
    """
    ahora = int(datetime.now(timezone.utc).timestamp())
    if datos_token["expires_at"] > ahora + 60:
        return datos_token["access_token"]

    payload = {
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "grant_type": "refresh_token",
        "refresh_token": datos_token["refresh_token"],
    }
    respuesta = requests.post(URL_TOKEN, data=payload).json()

    if "access_token" not in respuesta:
        raise RuntimeError(f"No se pudo refrescar el token de {atleta_matchkey}: {respuesta}")

    nuevo_access = respuesta["access_token"]
    nuevo_refresh = respuesta["refresh_token"]
    nuevo_expira = respuesta["expires_at"]

    celda = _con_reintentos(lambda: hoja.find(atleta_matchkey, in_column=1))
    if celda:
        fila_valores = [atleta_matchkey, nuevo_access, nuevo_refresh, str(nuevo_expira)]
        _con_reintentos(lambda: hoja.update(f"A{celda.row}:D{celda.row}", [fila_valores]))

    return nuevo_access


# -----------------------------------------------------------------------
# LECTURA DE ACTIVIDADES
# -----------------------------------------------------------------------
def obtener_actividades_periodo(access_token, fecha_inicio, fecha_fin):
    """Trae todas las actividades del atleta entre dos fechas (datetime), paginando."""
    headers = {"Authorization": f"Bearer {access_token}"}
    params = {
        "after": int(fecha_inicio.timestamp()),
        "before": int(fecha_fin.timestamp()),
        "per_page": 100,
        "page": 1,
    }
    actividades = []
    while True:
        respuesta = requests.get(URL_ACTIVIDADES, headers=headers, params=params)
        datos = respuesta.json()
        if not isinstance(datos, list) or not datos:
            break
        actividades.extend(datos)
        if len(datos) < 100:
            break
        params["page"] += 1
    return actividades


# -----------------------------------------------------------------------
# AGREGACIÓN POR DISCIPLINA
# -----------------------------------------------------------------------
def procesar_actividades(actividades):
    """
    Agrupa las actividades por disciplina y calcula, para cada una:
    tiempo (min), distancia (km), salida más larga (km),
    velocidad promedio y máxima (km/h), desnivel acumulado (m).
    Además calcula pulso y potencia promedio/máxima del atleta (no por disciplina).
    """
    crudo = {
        d: {"tiempo_seg": 0, "distancia_m": 0.0, "salida_mas_larga_m": 0.0,
            "vel_max_ms": 0.0, "suma_vel_ponderada": 0.0, "desnivel_m": 0.0,
            "num_actividades": 0}
        for d in DISCIPLINAS
    }
    hr_vals, hr_max = [], 0
    watt_vals, watt_max = [], 0

    for act in actividades:
        disciplina = MAPEO_TIPOS.get(act.get("type"))
        if disciplina is None:
            continue

        d = crudo[disciplina]
        tiempo = act.get("moving_time", 0) or 0
        distancia = act.get("distance", 0) or 0

        d["tiempo_seg"] += tiempo
        d["distancia_m"] += distancia
        d["salida_mas_larga_m"] = max(d["salida_mas_larga_m"], distancia)
        d["vel_max_ms"] = max(d["vel_max_ms"], act.get("max_speed", 0) or 0)
        d["suma_vel_ponderada"] += (act.get("average_speed", 0) or 0) * tiempo
        d["desnivel_m"] += act.get("total_elevation_gain", 0) or 0
        d["num_actividades"] += 1

        if act.get("average_heartrate"):
            hr_vals.append(act["average_heartrate"])
        if act.get("max_heartrate"):
            hr_max = max(hr_max, act["max_heartrate"])
        if act.get("average_watts"):
            watt_vals.append(act["average_watts"])
        if act.get("max_watts"):
            watt_max = max(watt_max, act["max_watts"])

    resultado = {}
    for disciplina, d in crudo.items():
        vel_prom_ms = (d["suma_vel_ponderada"] / d["tiempo_seg"]) if d["tiempo_seg"] > 0 else 0
        resultado[disciplina] = {
            "tiempo_min": round(d["tiempo_seg"] / 60),
            "distancia_km": round(d["distancia_m"] / 1000, 2),
            "salida_mas_larga_km": round(d["salida_mas_larga_m"] / 1000, 2),
            "velocidad_promedio_kmh": round(vel_prom_ms * 3.6, 2),
            "velocidad_maxima_kmh": round(d["vel_max_ms"] * 3.6, 2),
            "desnivel_m": round(d["desnivel_m"]),
            "num_actividades": d["num_actividades"],
        }

    resultado["pulso_promedio"] = round(sum(hr_vals) / len(hr_vals)) if hr_vals else None
    resultado["pulso_maximo"] = round(hr_max) if hr_max else None
    resultado["potencia_promedio"] = round(sum(watt_vals) / len(watt_vals)) if watt_vals else None
    resultado["potencia_maxima"] = round(watt_max) if watt_max else None

    return resultado


# -----------------------------------------------------------------------
# TABLA COMPLETA DEL EQUIPO (modo automático de app.py)
# -----------------------------------------------------------------------
def traer_datos_semana_automatico(fecha_inicio, fecha_fin):
    """
    Trae y agrega, para TODOS los atletas conectados en la bóveda, sus
    actividades entre fecha_inicio y fecha_fin (objetos date, inclusive).

    Devuelve (df, errores):
    - df: mismas columnas que produce procesar_strava_excel() en app.py
      (Deportista, N_Mins_Real, B_Mins_Real, R_Mins_Real, T_Mins_Real),
      más columnas nuevas (distancia, velocidad, desnivel, pulso,
      potencia) que fases posteriores usarán para los reportes nuevos.
    - errores: lista de (nombre_atleta, mensaje) para quienes fallaron
      (ej: token de Strava dejó de ser válido y hay que reconectarlo).
    """
    boveda, hoja = leer_atletas_boveda()
    inicio_dt = _inicio_dia_chile(fecha_inicio)
    fin_dt = _fin_dia_chile(fecha_fin)

    filas = []
    errores = []

    for atleta, datos_token in boveda.items():
        try:
            access_token = refrescar_token_si_necesario(atleta, datos_token, hoja)
            actividades = obtener_actividades_periodo(access_token, inicio_dt, fin_dt)
            resumen = procesar_actividades(actividades)
        except Exception as e:
            errores.append((atleta, str(e)))
            continue

        nat, bici, trote = resumen["Natación"], resumen["Ciclismo"], resumen["Trote"]
        filas.append({
            "Deportista": atleta,
            "N_Mins_Real": nat["tiempo_min"],
            "B_Mins_Real": bici["tiempo_min"],
            "R_Mins_Real": trote["tiempo_min"],
            "T_Mins_Real": nat["tiempo_min"] + bici["tiempo_min"] + trote["tiempo_min"],
            "N_Km_Real": nat["distancia_km"],
            "B_Km_Real": bici["distancia_km"],
            "R_Km_Real": trote["distancia_km"],
            "B_Salida_Mas_Larga_Km": bici["salida_mas_larga_km"],
            "R_Salida_Mas_Larga_Km": trote["salida_mas_larga_km"],
            "B_Vel_Prom_Kmh": bici["velocidad_promedio_kmh"],
            "B_Vel_Max_Kmh": bici["velocidad_maxima_kmh"],
            "R_Vel_Prom_Kmh": trote["velocidad_promedio_kmh"],
            "R_Vel_Max_Kmh": trote["velocidad_maxima_kmh"],
            "B_Desnivel_M": bici["desnivel_m"],
            "R_Desnivel_M": trote["desnivel_m"],
            "Pulso_Promedio": resumen["pulso_promedio"],
            "Pulso_Maximo": resumen["pulso_maximo"],
            "Potencia_Promedio": resumen["potencia_promedio"],
            "Potencia_Maxima": resumen["potencia_maxima"],
        })

    df = pd.DataFrame(filas)
    return df, errores
