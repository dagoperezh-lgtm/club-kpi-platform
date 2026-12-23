# *****************************************************************************
# SECCIÓN 1: NÚCLEO DE NORMALIZACIÓN Y CONVERSIÓN (VERSIÓN EXTENDIDA HH:MM)
# *****************************************************************************
# Esta sección garantiza que los nombres de los deportistas coincidan 
# perfectamente (MatchKey) y que los tiempos de entrenamiento se conviertan 
# a minutos numéricos para poder calcular los KPIs de adherencia (TPI).

import os
import streamlit as st
import pandas as pd
import numpy as np
import re
import io
import zipfile
import unicodedata
import random
from datetime import time, datetime, date, timedelta
from zoneinfo import ZoneInfo

import semanas
from semanas import es_columna_semana, clave_orden

# Librerías de Word
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# -----------------------------------------------------------------------------
# 1.1 NORMALIZACIÓN DE IDENTIDAD (ELIMINA EL ERROR DE NOMBRES CON TILDES)
# -----------------------------------------------------------------------------
def clean_string(text):
    """
    Función de Normalización Absoluta.
    Convierte 'Dagoberto Pérez' y 'DAGOBERTO PEREZ' en el mismo código único.
    Sin esto, el sistema crea filas duplicadas o llena el Maestro con ceros.
    """
    if text is None or pd.isna(text):
        return ""
    
    # Paso 1: Convertir a string, eliminar espacios en los extremos y pasar a MAYÚSCULAS
    nombre_sucio = str(text).strip().upper()
    
    # Paso 2: Normalizar usando NFKD (Descompone caracteres como 'é' en 'e' + '´')
    nombre_normalizado_nfkd = unicodedata.normalize('NFKD', nombre_sucio)
    
    # Paso 3: Filtrar solo los caracteres que no sean marcas de combinación (tildes)
    # Esto elimina físicamente el acento del caracter.
    nombre_sin_tildes = "".join([c for c in nombre_normalizado_nfkd if not unicodedata.combining(c)])

    # Paso 4: Quitar emojis, banderas, comillas y otros símbolos, y dejar un
    # solo espacio entre palabras. Así "Andre Hausberger 🇦🇹" y
    # "Andre  Hausberger" quedan como el mismo atleta.
    nombre_sin_simbolos = re.sub(r'[^A-Z0-9_ ]+', ' ', nombre_sin_tildes)
    nombre_limpio_final = re.sub(r'\s+', ' ', nombre_sin_simbolos).strip()

    return nombre_limpio_final

# -----------------------------------------------------------------------------
# 1.2 CONVERSOR ARITMÉTICO UNIVERSAL (MOTOR ADAPTADO A HH:MM Y TIMEDELTA)
# -----------------------------------------------------------------------------
def to_mins(valor):
    """
    Motor de Conversión de Ingeniería. 
    Transforma cualquier entrada (Texto HH:MM, Timedelta, Decimal) 
    en un número entero de minutos para permitir el cálculo del TPI.
    """
    # Si la celda está vacía, el valor es 0
    if valor is None:
        return 0
    try:
        if pd.isna(valor):
            return 0
    except (TypeError, ValueError):
        pass

    # SALVAVIDAS CRÍTICO 1: duraciones (Timedelta de Pandas o timedelta de Python).
    # Es como el Maestro guarda ahora los tiempos, y como Excel entrega las
    # celdas con formato [h]:mm (incluye semanas de más de 24 horas).
    if isinstance(valor, timedelta):
        return int(valor.total_seconds() // 60)

    # SALVAVIDAS CRÍTICO 2: El valor es un decimal de Excel (1.0 = 24 horas).
    # Un decimal con parte fraccionaria es siempre una fracción de día, aunque
    # sea mayor que 1 (ej: 2.09 = 50:10 horas). Un entero se interpreta como
    # minutos escritos a mano (ej: 45).
    if isinstance(valor, (bool, np.bool_)):
        return 0
    if isinstance(valor, (int, float, np.integer, np.floating)):
        valor = float(valor)
        if valor <= 0:
            return 0
        if valor.is_integer():
            return int(valor)
        return int(round(valor * 1440))

    # SALVAVIDAS 3: objetos de fecha/hora de Python.
    # Excel entrega una celda con formato "h:mm" mayor a 24 horas como una
    # fecha de 1900 (ej: 26:10 -> 1900-01-01 02:10). Los días se recuperan
    # contando desde el 31-12-1899, que es el "día cero" de Excel.
    if isinstance(valor, datetime):
        minutos_del_dia = (valor.hour * 60) + valor.minute
        if valor.year <= 1900:
            dias = (valor.date() - date(1899, 12, 31)).days
            return (dias * 1440) + minutos_del_dia
        return minutos_del_dia
    if isinstance(valor, time):
        return (valor.hour * 60) + valor.minute
    
    # Convertir a texto para análisis de patrones
    s = str(valor).strip().lower()
    
    # Lista de exclusión: valores que Strava o Excel ponen cuando no hay actividad
    lista_basura = ['--:--', '0', '', '00:00', '00:00:00', 'nc', 'nan', 'none']
    if s in lista_basura:
        return 0
    
    try:
        # Fallback de seguridad adicional para Timedeltas que llegan como texto
        if 'days' in s or 'day' in s:
            partes_espacio = s.split()
            dias = int(partes_espacio[0])
            tiempo_str = partes_espacio[-1]
            t_parts = tiempo_str.split(':')
            horas = int(t_parts[0])
            minutos = int(t_parts[1].split('.')[0])
            return (dias * 1440) + (horas * 60) + minutos

        # FORMATO PRINCIPAL ESPERADO: HH:MM (Opcionalmente HH:MM:SS)
        if ':' in s:
            partes = s.split(':')
            horas = int(partes[0])
            # Al tomar fijamente el índice [1], funciona perfecto tanto si el archivo
            # trae "02:30" (2 partes) como si trae "02:30:00" (3 partes).
            minutos = int(partes[1].split('.')[0])
            return (horas * 60) + minutos
            
        # SALVAVIDAS 4: Formato de texto de Strava (ej: '1h 22m' o '45min')
        patron_horas = re.search(r'(\d+)\s*h', s)
        patron_minutos = re.search(r'(\d+)\s*m', s)
        
        total_h = int(patron_horas.group(1)) * 60 if patron_horas else 0
        total_m = int(patron_minutos.group(1)) if patron_minutos else 0
        
        if total_h > 0 or total_m > 0:
            return total_h + total_m
            
        # SALVAVIDAS 5: Si por error de tipeo es solo un número suelto (ej: "45")
        if s.isdigit():
            return int(s)
            
    except Exception:
        # Si algo falla en la conversión de esta celda, devolvemos 0 para no romper el lote
        return 0
        
    return 0

# -----------------------------------------------------------------------------
# 1.3 FORMATEADOR VISUAL PARA REPORTES (HH:MM ESTRICTO)
# -----------------------------------------------------------------------------
def to_hhmm_display(minutos):
    """
    Convierte los minutos numéricos de vuelta a un formato legible 
    para las tablas de los reportes Word. Limitado a HH:MM por instrucción.
    """
    if minutos is None or pd.isna(minutos):
        minutos = 0
    if isinstance(minutos, timedelta):
        minutos = minutos.total_seconds() / 60
    minutos = int(round(float(minutos)))
    signo = "-" if minutos < 0 else ""
    minutos = abs(minutos)
    horas = minutos // 60
    minutos_restantes = minutos % 60
    
    # Entrega formato 02:30 (sin los segundos finales)
    return f"{signo}{horas:02d}:{minutos_restantes:02d}"


# *****************************************************************************
# SECCIÓN 2: MOTORES DE EXTRACCIÓN Y PARSEO (STRAVA Y PLAN INDIVIDUAL)
# *****************************************************************************
# Esta sección lee los archivos Excel de entrada y los transforma en tablas
# estandarizadas. Garantiza que las columnas se identifiquen correctamente
# sin importar ligeras variaciones en los nombres generados por Strava.

# -----------------------------------------------------------------------------
# 2.1 PARSER DE EXCEL SEMANAL (CAPTURADOR DE DATOS REALES DE STRAVA)
# -----------------------------------------------------------------------------
def procesar_strava_excel(archivo_excel):
    """
    Escanea el Excel descargado de Strava buscando las columnas clave.
    Utiliza búsqueda semántica explícita para ser inmune a cambios de formato.
    """
    # Cargar el archivo Excel crudo en un DataFrame de Pandas
    df_raw = pd.read_excel(archivo_excel)
    columnas_originales = df_raw.columns
    
    # Variables de control para almacenar los nombres reales de las columnas encontradas
    columna_nombre = None
    columna_natacion = None
    columna_ciclismo = None
    columna_trote = None
    
    # --- Búsqueda de la columna de Identidad (Deportista / Nombre) ---
    for col in columnas_originales:
        col_limpia = clean_string(str(col))
        if 'DEPORTISTA' in col_limpia or 'NOMBRE' in col_limpia or 'NAME' in col_limpia:
            columna_nombre = col
            break
            
    # Fallback de seguridad extrema: Si no encuentra columna de nombre, asume que es la primera
    if columna_nombre is None:
        columna_nombre = columnas_originales[0]
        
    # --- Búsqueda de la columna de Natación ---
    for col in columnas_originales:
        col_limpia = clean_string(str(col))
        if 'NATAC' in col_limpia or 'PISCINA' in col_limpia or 'SWIM' in col_limpia:
            columna_natacion = col
            break
            
    # --- Búsqueda de la columna de Ciclismo ---
    for col in columnas_originales:
        col_limpia = clean_string(str(col))
        if 'BICI' in col_limpia or 'CICLIS' in col_limpia or 'RIDE' in col_limpia:
            columna_ciclismo = col
            break
            
    # --- Búsqueda de la columna de Trote ---
    for col in columnas_originales:
        col_limpia = clean_string(str(col))
        if 'TROTE' in col_limpia or 'RUN' in col_limpia or 'CARRERA' in col_limpia:
            columna_trote = col
            break

    # --- Construcción del DataFrame Limpio y Purificado ---
    # Aquí creamos la estructura interna que el resto del sistema consumirá sin errores
    df_limpio = pd.DataFrame()
    
    # Asignamos la identidad
    df_limpio['Deportista'] = df_raw[columna_nombre]
    
    # Aplicamos el motor aritmético (to_mins de la Sección 1) a cada celda de las disciplinas
    if columna_natacion is not None:
        df_limpio['N_Mins_Real'] = df_raw[columna_natacion].apply(to_mins)
    else:
        # Si Strava no trae la columna, rellenamos con 0 explícitamente
        df_limpio['N_Mins_Real'] = 0
        
    if columna_ciclismo is not None:
        df_limpio['B_Mins_Real'] = df_raw[columna_ciclismo].apply(to_mins)
    else:
        df_limpio['B_Mins_Real'] = 0
        
    if columna_trote is not None:
        df_limpio['R_Mins_Real'] = df_raw[columna_trote].apply(to_mins)
    else:
        df_limpio['R_Mins_Real'] = 0
        
    # Calculamos el tiempo total real de la semana como la suma exacta de las tres disciplinas
    df_limpio['T_Mins_Real'] = df_limpio['N_Mins_Real'] + df_limpio['B_Mins_Real'] + df_limpio['R_Mins_Real']

    return limpiar_filas_semana(df_limpio)


def limpiar_filas_semana(df_semana):
    """
    Quita las filas sin nombre válido (vacías, "0", filas de totales) y deja
    una sola fila por atleta. Si un atleta aparece dos veces en la misma
    semana, se queda la fila con más minutos.
    """
    df = df_semana.copy()
    df['Deportista'] = df['Deportista'].astype(str).str.strip()
    llaves = df['Deportista'].apply(clean_string)
    filas_validas = ~llaves.isin(LLAVES_BASURA) & ~llaves.str.startswith('TOTAL')
    df = df[filas_validas].copy()
    df['_llave'] = llaves[filas_validas]
    df = df.sort_values('T_Mins_Real', ascending=False, kind='stable')
    df = df.drop_duplicates(subset='_llave', keep='first')
    return df.drop(columns='_llave').sort_index().reset_index(drop=True)


# Llaves de nombre que no corresponden a un atleta real (filas basura del Maestro).
LLAVES_BASURA = {'', '0', 'NAN', 'NONE', 'NAT', 'NULL'}

# Límites de velocidad creíbles (km/h). Por encima son errores de GPS y no
# deben entrar a rankings ni récords.
LIMITES_VELOCIDAD_KMH = {
    'B_Vel_Prom_Kmh': 60, 'B_Vel_Max_Kmh': 100,
    'R_Vel_Prom_Kmh': 25, 'R_Vel_Max_Kmh': 30,
}


def sanear_metricas_strava(df_semana):
    """Deja vacías las velocidades imposibles (picos de GPS) antes de rankear o guardar."""
    df = df_semana.copy()
    for columna, limite in LIMITES_VELOCIDAD_KMH.items():
        if columna in df.columns:
            valores = pd.to_numeric(df[columna], errors='coerce')
            df[columna] = valores.where(valores <= limite)
    return df

# -----------------------------------------------------------------------------
# 2.2 PARSER DEL PLAN INDIVIDUAL (METAS ESPECÍFICAS)
# -----------------------------------------------------------------------------
def procesar_plan_individual(archivo_plan):
    """
    Carga el archivo Excel con las metas individuales de los deportistas.
    Asegura que la identidad se procese con la misma llave (MatchKey) para un cruce perfecto.
    """
    if archivo_plan is None:
        # Si el usuario decide no cargar un plan individual, devolvemos un DataFrame vacío.
        # El sistema detectará esto y aplicará automáticamente las Metas Globales del Sidebar.
        return pd.DataFrame()
        
    # Cargar el Excel de plan de entrenamiento
    df_plan = pd.read_excel(archivo_plan)
    
    # Verificación de seguridad: Evitar procesar archivos que vengan en blanco
    if df_plan.empty:
        return pd.DataFrame()
    
    # Asumimos estrictamente que la primera columna contiene la identidad del deportista
    columna_nombres_plan = df_plan.columns[0]
    
    # Generamos la llave maestra de cruce usando la normalización de la Sección 1
    df_plan['MatchKey'] = df_plan[columna_nombres_plan].apply(clean_string)
    
    return df_plan
    
# *****************************************************************************
# SECCIÓN 3: MOTOR NARRATIVO PRO CHILE - NIVEL 2 (CONTEXTUAL)
# *****************************************************************************

import random

PILAS_COMENTARIOS = {}

# Registro de frases ya entregadas a cada atleta dentro del reporte que se
# está generando ahora mismo (se reinicia al comenzar cada reporte). Evita
# que un mismo atleta reciba la frase idéntica dos veces en el mismo
# documento (ej. en la sección "Completos" y luego en "Ciclismo").
HISTORIAL_FRASES_ATLETA = {}

# Memoria entre semanas: frases que cada atleta (o el club, en los insights)
# recibió en las últimas semanas. Se lee y se guarda en la hoja oculta
# '_Memoria_Frases' del Maestro, para no repetir la misma frase semana a semana.
MEMORIA_FRASES_RECIENTES = {}
FRASES_ENTREGADAS_REPORTE = []

# Cuántas semanas anteriores se recuerdan para no repetir frases.
SEMANAS_MEMORIA_FRASES = 4
HOJA_MEMORIA_FRASES = '_Memoria_Frases'
CLAVE_CLUB = '__CLUB__'

def reiniciar_historial_frases(df_memoria=None, etiqueta_semana=None):
    """
    Deja el motor de frases limpio para un reporte nuevo y carga la memoria
    de las semanas anteriores (sin contar la semana que se está procesando,
    por si es una corrección de una semana ya procesada).
    """
    global HISTORIAL_FRASES_ATLETA, PILAS_COMENTARIOS, MEMORIA_FRASES_RECIENTES, FRASES_ENTREGADAS_REPORTE
    HISTORIAL_FRASES_ATLETA = {}
    PILAS_COMENTARIOS = {}
    MEMORIA_FRASES_RECIENTES = {}
    FRASES_ENTREGADAS_REPORTE = []

    if df_memoria is None or df_memoria.empty:
        return
    columnas = {'Semana', 'Atleta', 'Clave', 'Frase'}
    if not columnas.issubset(df_memoria.columns):
        return
    df_previas = df_memoria[df_memoria['Semana'].astype(str) != str(etiqueta_semana)]
    semanas_previas = sorted({str(s) for s in df_previas['Semana']}, key=clave_orden)
    semanas_recordadas = set(semanas_previas[-SEMANAS_MEMORIA_FRASES:])
    for _, fila in df_previas.iterrows():
        if str(fila['Semana']) in semanas_recordadas:
            llave = (str(fila['Atleta']), str(fila['Clave']))
            MEMORIA_FRASES_RECIENTES.setdefault(llave, set()).add(str(fila['Frase']))


def construir_memoria_frases(df_memoria_anterior, etiqueta_semana):
    """Devuelve la hoja '_Memoria_Frases' actualizada con las frases de este reporte."""
    filas_nuevas = pd.DataFrame(
        [{'Semana': etiqueta_semana, 'Atleta': atleta, 'Clave': clave, 'Frase': frase}
         for atleta, clave, frase in FRASES_ENTREGADAS_REPORTE],
        columns=['Semana', 'Atleta', 'Clave', 'Frase'])
    if df_memoria_anterior is not None and not df_memoria_anterior.empty and 'Semana' in df_memoria_anterior.columns:
        previas = df_memoria_anterior[df_memoria_anterior['Semana'].astype(str) != str(etiqueta_semana)]
        df_total = pd.concat([previas[['Semana', 'Atleta', 'Clave', 'Frase']], filas_nuevas], ignore_index=True)
    else:
        df_total = filas_nuevas
    semanas_guardadas = sorted({str(s) for s in df_total['Semana']}, key=clave_orden)
    semanas_a_conservar = set(semanas_guardadas[-(SEMANAS_MEMORIA_FRASES + 1):])
    return df_total[df_total['Semana'].astype(str).isin(semanas_a_conservar)].reset_index(drop=True)

# -----------------------------------------------------------------------------
# 3.1 CONSTANTES Y CLASIFICADORES
# -----------------------------------------------------------------------------

UMBRAL_MEJORA = 15
UMBRAL_BAJA = -15
ZONA_ROJO = 70
ZONA_AMARILLO = 90

def clasificar_estado(diff_hist_mins):
    if diff_hist_mins is None:
        return 'primer_registro'
    if diff_hist_mins > UMBRAL_MEJORA:
        return 'mejora'
    if diff_hist_mins < UMBRAL_BAJA:
        return 'baja'
    return 'estable'

def clasificar_zona_tpi(tpi_valor):
    if tpi_valor < ZONA_ROJO:
        return 'rojo'
    if tpi_valor <= ZONA_AMARILLO:
        return 'amarillo'
    return 'verde'

def clasificar_contexto_disciplinas(mins_n, mins_b, mins_r):
    faltantes = []
    if mins_n == 0: faltantes.append('natación')
    if mins_b == 0: faltantes.append('ciclismo')
    if mins_r == 0: faltantes.append('trote')
    if not faltantes:
        return 'completo', []
    if len(faltantes) == 3:
        return 'sin_actividad', faltantes
    return 'incompleto', faltantes

def obtener_frase_base(clave, pool_frases, atleta=None):
    """
    Elige una frase del pool sin repetir:
    1. Evita las frases que este atleta ya recibió en este reporte y en las
       últimas semanas (memoria '_Memoria_Frases').
    2. Si ya las recibió todas, acepta repetir una de semanas anteriores,
       pero nunca una del mismo reporte (salvo que el pool sea muy chico).
    La "pila" barajada reparte las frases entre atletas distintos, para que
    no todos reciban la misma en la misma semana.
    """
    pool = [str(f) for f in pool_frases]
    if not pool:
        return ""

    quien = str(atleta) if atleta is not None else CLAVE_CLUB
    usadas_reporte = HISTORIAL_FRASES_ATLETA.setdefault(quien, {}).setdefault(clave, set())
    usadas_recientes = MEMORIA_FRASES_RECIENTES.get((quien, clave), set())

    candidatas = pool
    for excluir in (usadas_reporte | usadas_recientes, usadas_reporte):
        filtradas = [f for f in pool if f not in excluir]
        if filtradas:
            candidatas = filtradas
            break

    pila = PILAS_COMENTARIOS.setdefault(clave, [])
    if not any(f in candidatas for f in pila):
        pila[:] = random.sample(pool, len(pool))

    frase = None
    for i in range(len(pila) - 1, -1, -1):
        if pila[i] in candidatas:
            frase = pila.pop(i)
            break
    if frase is None:
        frase = random.choice(candidatas)

    usadas_reporte.add(frase)
    FRASES_ENTREGADAS_REPORTE.append((quien, clave, frase))
    return frase

# -----------------------------------------------------------------------------
# 3.2 BANCOS DE FRASES CONTEXTUALES
# REGLA DE ORO:
# - Frases de ESTADO grupal: todas inician con {atleta}
# - Frases de TPI grupal: sin {atleta}, usan "su" o impersonal
# - Frases de DISCIPLINAS grupal: sin {atleta}, usan impersonal
# - Frases individuales: segunda persona, sin {atleta}
# -----------------------------------------------------------------------------

FRASES = {

    # -------------------------------------------------------------------------
    # ESTADO — grupal (TODAS inician con {atleta})
    # -------------------------------------------------------------------------
    'estado_mejora_grupal': [
        "{atleta} superó su propia media histórica esta semana. La diferencia se nota en los números.",
        "{atleta} llegó con más energía que de costumbre. El trabajo acumulado está dando frutos.",
        "{atleta} entregó más de lo habitual. El cuerpo respondió y el registro lo confirma.",
        "{atleta} rompió su promedio habitual con una carga que merece reconocimiento.",
        "{atleta} está en tendencia ascendente. Una semana para recordar en su historial personal.",
        "{atleta} se exigió más que de costumbre y el resultado está a la vista en la tabla.",
        "{atleta} evolucionó de forma concreta esta semana. Los minutos acumulados no mienten.",
        "{atleta} demostró que el techo siempre puede subir. Su media histórica quedó atrás.",
    ],
    'estado_estable_grupal': [
        "{atleta} mantuvo su ritmo habitual. La consistencia también es una forma de progreso.",
        "{atleta} estuvo dentro de lo esperado esta semana. Sostener el nivel no es poca cosa.",
        "{atleta} en su línea habitual. Sin grandes cambios, pero sin retrocesos.",
        "{atleta} gestionó la semana con regularidad. El entrenamiento invisible se construye así.",
        "{atleta} no sorprende, pero tampoco decepciona. La constancia es su firma.",
        "{atleta} en crucero esta semana. Volumen similar a su media histórica, buen control de carga.",
        "{atleta} mostró madurez deportiva. Sin grandes oscilaciones, plan respetado.",
        "{atleta} consolidó su semana sin altibajos. A veces consolidar es lo correcto.",
    ],
    'estado_baja_grupal': [
        "{atleta} tuvo una semana más liviana que de costumbre. Puede ser estrategia o puede ser señal.",
        "{atleta} bajó respecto a su media histórica. Una semana para retomar el ritmo.",
        "{atleta} registró menos minutos que su promedio. La próxima semana es la oportunidad.",
        "{atleta} estuvo por debajo de su nivel habitual. No es drama, pero sí una señal.",
        "{atleta} tuvo una semana corta. El historial personal pide un poco más la próxima vez.",
        "{atleta} no llegó a su media esta semana. A veces el cuerpo manda, otras veces manda la agenda.",
        "{atleta} bajó el volumen respecto a semanas anteriores. La constancia se recupera, siempre.",
        "{atleta} estuvo bajo su línea base. El registro pide una respuesta la próxima semana.",
    ],
    'estado_primer_registro_grupal': [
        "{atleta} estrena su historial en MetriKM. Le damos la bienvenida al seguimiento semanal.",
        "{atleta} entra al sistema esta semana. Este es el punto de partida desde el cual todo se mide.",
        "{atleta} debuta en el registro semanal. Desde aquí se construye la base de datos personal.",
        "{atleta} deja su primera huella en el Maestro. La próxima semana ya hay con qué comparar.",
        "{atleta} aparece por primera vez en la tabla. Todo historial empieza con una primera semana.",
        "{atleta} suma su primer registro al Maestro. El seguimiento arranca desde esta semana.",
        "{atleta} inaugura su ficha en el sistema. Lo que viene se medirá contra este punto de partida.",
        "{atleta} se estrena en el historial del club. A partir de aquí queda todo registrado.",
    ],

    # -------------------------------------------------------------------------
    # ESTADO — individual (segunda persona, sin {atleta})
    # -------------------------------------------------------------------------
    'estado_mejora_individual': [
        "Esta semana superaste tu propia media histórica. Eso no pasa solo, es el resultado del trabajo.",
        "Tus números están por encima de tu promedio habitual. Sigue en esa dirección.",
        "Rompiste tu media histórica. Pequeño salto, gran señal de progresión.",
        "Mejor semana que tu promedio. El esfuerzo se tradujo directamente en los registros.",
        "Esta semana entrenaste más de lo que acostumbras. Tu historial personal te lo va a agradecer.",
        "Superaste tu línea base personal. Así se construye la progresión semana a semana.",
    ],
    'estado_estable_individual': [
        "Semana dentro de tu rango habitual. Mantener el nivel también es avanzar.",
        "Tus números están alineados con tu media histórica. Consistencia que se nota.",
        "Sin grandes cambios respecto a tus semanas anteriores. La regularidad es tu mejor aliada.",
        "Estuviste en tu zona de confort de volumen. A veces consolidar es lo correcto.",
        "Semana estable. Tu historial muestra que este es tu ritmo base, y eso tiene valor.",
        "Dentro de tu media histórica. El cuerpo y el plan estuvieron sincronizados esta semana.",
    ],
    'estado_baja_individual': [
        "Esta semana entrenaste menos que tu promedio habitual. La próxima es la oportunidad de retomar.",
        "Tus minutos bajaron respecto a tu media histórica. ¿Semana complicada o descanso planificado?",
        "Registro por debajo de tu línea base. No es para alarmarse, pero sí para retomar el ritmo pronto.",
        "Volumen más bajo que de costumbre. Tu historial pide un poco más la próxima semana.",
        "Estuviste bajo tu media personal. El cuerpo a veces necesita bajar, pero hay que volver.",
        "Semana liviana comparada con tu historial. La consistencia se recupera, una semana a la vez.",
    ],
    'estado_primer_registro_individual': [
        "Esta es tu primera semana registrada en MetriKM. Desde aquí se construye todo.",
        "Te damos la bienvenida al seguimiento semanal. Este registro es el punto de partida de tu historial personal.",
        "Primera semana en el sistema. La próxima ya tendrás con qué compararte.",
        "Debut en el Maestro. A partir de ahora cada semana suma a tu base de datos personal.",
        "Tu historial arranca hoy. Cada semana que sigue se compara contra este primer registro.",
        "Primer registro guardado. De aquí en adelante puedes seguir tu propia evolución.",
    ],

    # -------------------------------------------------------------------------
    # ZONA TPI — grupal (sin {atleta}, impersonal)
    # -------------------------------------------------------------------------
    'tpi_rojo_grupal': [
        "El plan existía. Los minutos, menos. Queda una conversación pendiente con la agenda.",
        "Adherencia baja esta semana. El plan es una intención, el registro es la realidad.",
        "Cumplió una parte del plan. La otra parte queda pendiente para la próxima semana.",
        "TPI en zona roja. No es el fin del mundo, pero sí una señal clara.",
        "El plan y la semana real tuvieron poco contacto. Hay margen de mejora evidente.",
        "Cumplimiento bajo esta semana. La planificación vale lo que se ejecuta.",
    ],
    'tpi_amarillo_grupal': [
        "Cumplió una buena parte del plan. Faltó poco para llegar a la zona verde.",
        "Adherencia razonable. El trabajo estuvo, aunque no al 100% de lo planificado.",
        "En zona amarilla de TPI. Va por buen camino, con espacio para ajustar la próxima semana.",
        "Cerca del objetivo de cumplimiento. El motor está encendido, falta un poco de bencina.",
        "Buena adherencia, sin ser perfecta. Eso también es parte del proceso.",
        "Rozó la zona verde. Un pequeño ajuste la próxima semana puede marcar la diferencia.",
    ],
    'tpi_verde_grupal': [
        "Ejecutó el plan con precisión. Eso no es suerte, es disciplina.",
        "Zona verde de adherencia. El plan se respetó y los números lo demuestran.",
        "Cumplimiento ejemplar. Cuando el plan y la ejecución coinciden, el progreso es inevitable.",
        "Clavó el plan esta semana. Referente de adherencia para el club.",
        "TPI en verde. Planificó bien y ejecutó mejor. Así se hace.",
        "Adherencia total. El equipo técnico tiene poco que corregir esta semana.",
    ],

    # -------------------------------------------------------------------------
    # ZONA TPI — individual (segunda persona, sin {atleta})
    # -------------------------------------------------------------------------
    'tpi_rojo_individual': [
        "Tu adherencia al plan estuvo baja esta semana. El plan es una hoja de ruta, no una sugerencia.",
        "TPI en zona roja. Hubo una brecha importante entre lo planificado y lo ejecutado.",
        "Esta semana el plan y tu ejecución no se encontraron mucho. La próxima es la oportunidad.",
        "Cumplimiento bajo. ¿Qué pasó esta semana? Vale la pena revisarlo antes de la siguiente.",
        "Tu adherencia necesita atención. El plan existe por una razón, y esta semana quedó corto.",
    ],
    'tpi_amarillo_individual': [
        "Buena adherencia, aunque con espacio para mejorar. Estuviste cerca de la zona verde.",
        "Tu TPI está en amarillo. El esfuerzo estuvo, faltó un poco más para cerrar el plan completo.",
        "Cerca del objetivo de cumplimiento. Un ajuste pequeño la próxima semana puede llevarte al verde.",
        "Adherencia razonable. El plan se respetó en buena parte, pero hay margen de mejora.",
        "Zona amarilla de TPI. Vas por buen camino, sin llegar al tope. La próxima semana tienes el dato.",
    ],
    'tpi_verde_individual': [
        "Adherencia en zona verde. Planificaste bien y ejecutaste mejor. Eso es lo que construye progreso.",
        "TPI en verde. Esta semana el plan y tu ejecución estuvieron perfectamente alineados.",
        "Cumplimiento ejemplar. Pocas cosas son más valiosas en el entrenamiento que respetar el plan.",
        "Zona verde de adherencia. El equipo técnico no tiene mucho que corregirte esta semana.",
        "Ejecutaste el plan con precisión. Eso no es casualidad, es disciplina sostenida.",
    ],

    # -------------------------------------------------------------------------
    # CONTEXTO DISCIPLINAS — grupal (sin {atleta}, impersonal)
    # -------------------------------------------------------------------------
    'completo_grupal': [
        "Tocó el agua, los pedales y el asfalto. Triatleta completo en toda la extensión de la palabra.",
        "Las tres disciplinas registradas. Eso es lo que diferencia a un triatleta de un especialista.",
        "Ningún frente abandonado esta semana. Natación, ciclismo y trote, todos presentes.",
        "Semana completa. Tres disciplinas, tres registros, cero excusas.",
        "Cumplió el requisito fundamental: las tres disciplinas activas. El resto son detalles.",
    ],
    'completo_individual': [
        "Tres disciplinas registradas. Eso es exactamente lo que define a un triatleta.",
        "Natación, ciclismo y trote en tu registro semanal. Semana completa en toda regla.",
        "Las tres disciplinas activas esta semana. Sin atajos, sin disciplinas olvidadas.",
        "Tocaste el agua, los pedales y el asfalto. Semana de triatleta completo.",
        "Tres de tres. Así se construye la base para competir en las tres disciplinas.",
    ],
    'incompleto_grupal': [
        "Dejó {faltantes} fuera del registro. El triatlón tiene tres partes, no dos.",
        "Faltó {faltantes} en la semana. Una disciplina ausente es una debilidad que se acumula.",
        "Buen trabajo general, pero {faltantes} quedó en el tintero. La próxima semana, que no falte.",
        "Semana incompleta. {faltantes} no aparece en el registro y eso tiene un costo.",
        "{faltantes} ausente esta semana. Habrá que reencontrarse con esa disciplina pronto.",
    ],
    'incompleto_individual': [
        "Esta semana te faltó {faltantes}. El triatlón no perdona las disciplinas abandonadas.",
        "Faltó {faltantes} en tu registro. Una semana sin esa disciplina es ventaja para quienes sí la hicieron.",
        "Tu registro quedó incompleto: {faltantes} no aparece esta semana. Ojo con eso.",
        "Sin {faltantes} esta semana. La próxima, que no falte ninguna disciplina.",
        "{faltantes} ausente en tu semana. El triatlón cobra las tres disciplinas el día de la carrera.",
    ],
    'sin_actividad_grupal': [
        "Sin actividad registrada esta semana. Descanso, viaje o contratiempo, la próxima semana cuenta.",
        "Semana en blanco. El cuerpo a veces necesita parar, pero el plan no espera.",
        "No apareció en el registro esta semana. Esperamos su regreso pronto.",
    ],
    'sin_actividad_individual': [
        "Sin actividad registrada esta semana. La próxima semana es la oportunidad de retomar.",
        "No hubo registro esta semana. Pase lo que haya pasado, la siguiente empieza desde cero.",
        "Semana en blanco en tu historial. El plan sigue esperando, sin juzgar.",
    ],

    # -------------------------------------------------------------------------
    # DISCIPLINAS ESPECÍFICAS — grupal (sin {atleta}, solo {tiempo})
    # -------------------------------------------------------------------------
    'natacion_grupal': [
        "En natación sumó {tiempo}. El agua no miente y este registro lo confirma.",
        "Volumen acuático sólido: {tiempo} en piscina. La base aeróbica se construye con semanas así.",
        "En la piscina registró {tiempo} de trabajo técnico. La apertura del triatlón bien cubierta.",
        "{tiempo} de natación acumulados. Cada largo suma a la base que se necesita en carrera.",
        "Registro acuático de {tiempo}. La piscina es donde se gana el tiempo en el segmento más técnico.",
        "Fondo en el agua: {tiempo} de nado de calidad esta semana.",
    ],
    'ciclismo_grupal': [
        "Sobre los pedales acumuló {tiempo}. El segmento más largo del triatlón bien trabajado.",
        "Rodaje de {tiempo} esta semana. Las piernas tienen memoria y este volumen les habla.",
        "En bicicleta registró {tiempo}. El motor aeróbico agradece cada pedalada.",
        "{tiempo} de ciclismo en el registro. En ruta, el volumen es la base de todo lo demás.",
        "Pedaleo de {tiempo} netos. Las watts no se improvisan, se construyen semana a semana.",
        "Volumen de ciclismo: {tiempo}. Inversión directa en el segmento más largo de la carrera.",
    ],
    'trote_grupal': [
        "En trote cerró con {tiempo}. La carrera a pie es donde se define el triatlón.",
        "Running de {tiempo} esta semana. El asfalto tiene sus propias reglas y las respetó.",
        "Sumó {tiempo} de trote. Las piernas cansadas de la bici necesitan este trabajo.",
        "Registro de carrera a pie: {tiempo}. El último segmento se gana entrenando este volumen.",
        "{tiempo} de zancada en el asfalto. Aquí es donde muchos triatlones se ganan o se pierden.",
        "Volumen de trote: {tiempo}. Consistencia en running es consistencia en resultados.",
    ],

    # -------------------------------------------------------------------------
    # DISCIPLINAS ESPECÍFICAS — individual (segunda persona, sin {atleta})
    # -------------------------------------------------------------------------
    'natacion_individual': [
        "Sumaste {tiempo} en la piscina. El agua es el segmento más técnico y este volumen construye base.",
        "{tiempo} de natación en tu registro. Cada sesión en el agua mejora algo que no se ve en la bici ni en el trote.",
        "Tu volumen acuático esta semana: {tiempo}. La piscina te devuelve lo que le das.",
        "{tiempo} en el agua. Eso es técnica, resistencia y confianza para el segmento de apertura.",
        "Natación: {tiempo} esta semana. El primer segmento del triatlón se gana aquí, en el entrenamiento.",
    ],
    'ciclismo_individual': [
        "{tiempo} sobre los pedales esta semana. El segmento más largo del triatlón bien trabajado.",
        "Tu volumen de ciclismo: {tiempo}. Las piernas tienen memoria y este trabajo suma.",
        "{tiempo} de rodaje en tu registro. La bicicleta es donde se construye el motor aeróbico.",
        "Ciclismo: {tiempo} esta semana. Ese volumen se traduce en capacidad para el resto del recorrido.",
        "{tiempo} de pedaleo. En el triatlón, la bici es el segmento que más base requiere.",
    ],
    'trote_individual': [
        "{tiempo} de trote en tu registro. La carrera a pie es donde el triatlón se decide.",
        "Tu volumen de running esta semana: {tiempo}. Las piernas cansadas de la bici necesitan este trabajo.",
        "{tiempo} de zancada. El último segmento se entrena así, semana a semana.",
        "Trote: {tiempo} esta semana. El asfalto tiene sus propias reglas y este volumen las respeta.",
        "{tiempo} de carrera a pie. Aquí es donde muchos triatlones se ganan o se pierden.",
    ],

    # -------------------------------------------------------------------------
    # MÉTRICAS NUEVAS (Fase 3b) — un comentario simple por posición, con
    # {atleta} y {valor}. Mismo mecanismo de "pila sin repetir" que el resto.
    # -------------------------------------------------------------------------
    'distancia_natacion_grupal': [
        "{atleta} se metió al agua más que nadie esta semana con {valor} recorridos.",
        "{atleta} acumuló {valor} en la piscina, un volumen que impone respeto.",
        "{atleta} sigue construyendo base acuática: {valor} esta semana.",
        "{atleta} lideró el volumen de natación con {valor}.",
    ],
    'distancia_natacion_individual': [
        "Acumulaste {valor} en la piscina esta semana, un volumen que impone respeto.",
        "Sigues construyendo base acuática: {valor} esta semana.",
        "{valor} recorridos en el agua. Cada largo suma a tu base de fondo.",
    ],
    'distancia_ciclismo_grupal': [
        "{atleta} acumuló {valor} sobre la bicicleta esta semana.",
        "{atleta} devoró el asfalto: {valor} en total sobre dos ruedas.",
        "{atleta} lideró el volumen de ciclismo con {valor} recorridos.",
        "{atleta} se llevó el podio de kilómetros en bici con {valor}.",
    ],
    'distancia_ciclismo_individual': [
        "Acumulaste {valor} sobre la bicicleta esta semana.",
        "Devoraste el asfalto: {valor} en total sobre dos ruedas.",
        "{valor} recorridos en bici. Ese volumen se traduce en capacidad para el resto de la carrera.",
    ],
    'distancia_trote_grupal': [
        "{atleta} lideró el volumen de trote esta semana con {valor}.",
        "{atleta} acumuló {valor} corriendo, un volumen destacado.",
        "{atleta} se llevó el podio de kilómetros en trote con {valor}.",
        "{atleta} sigue construyendo base de fondo: {valor} esta semana.",
    ],
    'distancia_trote_individual': [
        "Acumulaste {valor} corriendo esta semana, un volumen destacado.",
        "Sigues construyendo base de fondo: {valor} esta semana.",
        "{valor} recorridos a pie. El último segmento se entrena así.",
    ],
    'salida_mas_larga_ciclismo_grupal': [
        "{atleta} se mandó la salida más larga del grupo: {valor}.",
        "{atleta} tuvo la rodada más extensa de la semana, con {valor}.",
        "{atleta} demostró piernas de fondo con una salida de {valor}.",
    ],
    'salida_mas_larga_ciclismo_individual': [
        "Tu salida más larga de la semana fue de {valor} — piernas de fondo.",
        "Te mandaste una rodada de {valor}, la más extensa de tu semana.",
    ],
    'salida_mas_larga_trote_grupal': [
        "{atleta} salió a correr más lejos que cualquiera esta semana: {valor}.",
        "{atleta} tuvo el trote más largo de la semana, con {valor}.",
        "{atleta} demostró resistencia con una salida de {valor}.",
    ],
    'salida_mas_larga_trote_individual': [
        "Tu salida más larga de la semana fue de {valor} — buena resistencia.",
        "Te fuiste a correr {valor} de una sola vez, tu trote más largo de la semana.",
    ],
    'velocidad_prom_ciclismo_grupal': [
        "{atleta} mantuvo el ritmo más alto del pelotón: {valor} de promedio.",
        "{atleta} pedaleó más rápido que nadie esta semana, a {valor} de promedio.",
        "{atleta} lideró en velocidad promedio sobre la bici con {valor}.",
    ],
    'velocidad_prom_ciclismo_individual': [
        "Tu velocidad promedio en bici esta semana fue de {valor}.",
        "Pedaleaste a {valor} de promedio esta semana.",
    ],
    'velocidad_prom_trote_grupal': [
        "{atleta} corrió al ritmo más rápido del equipo: {valor} de promedio.",
        "{atleta} lideró en velocidad promedio en trote con {valor}.",
        "{atleta} impuso el paso más exigente de la semana, a {valor}.",
    ],
    'velocidad_prom_trote_individual': [
        "Tu velocidad promedio en trote esta semana fue de {valor}.",
        "Corriste a {valor} de promedio esta semana.",
    ],
    'velocidad_max_ciclismo_grupal': [
        "{atleta} tocó la velocidad más alta de la semana: {valor}.",
        "{atleta} registró la punta de velocidad más alta en bici, {valor}, probablemente bajando algún cerro.",
        "{atleta} se llevó el podio de velocidad máxima con {valor}.",
    ],
    'velocidad_max_ciclismo_individual': [
        "Tu punta de velocidad más alta en bici esta semana fue {valor}.",
        "Tocaste los {valor} en tu mejor tramo de la semana.",
    ],
    'velocidad_max_trote_grupal': [
        "{atleta} tocó su punta de velocidad más alta en un sprint memorable: {valor}.",
        "{atleta} registró la velocidad máxima más alta en trote esta semana: {valor}.",
        "{atleta} se llevó el podio de velocidad máxima con {valor}.",
    ],
    'velocidad_max_trote_individual': [
        "Tu punta de velocidad más alta en trote esta semana fue {valor}.",
        "Tocaste los {valor} en tu mejor sprint de la semana.",
    ],
    'desnivel_ciclismo_grupal': [
        "{atleta} se fue a buscar cada cerro disponible: {valor} de desnivel acumulado.",
        "{atleta} lideró el desnivel en bici esta semana con {valor}.",
        "{atleta} no le teme a la pendiente: {valor} de escalada acumulada.",
    ],
    'desnivel_ciclismo_individual': [
        "Acumulaste {valor} de desnivel en bici esta semana.",
        "No le temes a la pendiente: {valor} de escalada acumulada.",
    ],
    'desnivel_trote_grupal': [
        "{atleta} buscó cada loma disponible en sus trotes: {valor} de desnivel acumulado.",
        "{atleta} lideró el desnivel en trote esta semana con {valor}.",
        "{atleta} no le teme a la pendiente: {valor} de escalada acumulada corriendo.",
    ],
    'desnivel_trote_individual': [
        "Acumulaste {valor} de desnivel corriendo esta semana.",
        "No le temes a la pendiente: {valor} de escalada acumulada.",
    ],
}

# -----------------------------------------------------------------------------
# 3.2b BANCOS DE FRASES PARA LOS INSIGHTS ESTRATÉGICOS DEL REPORTE GRUPAL
# Cada insight se arma con los datos reales de la semana. Las variables entre
# llaves se reemplazan con los números calculados. Usa la misma memoria
# anti-repetición que el resto de las frases (clave del club).
# -----------------------------------------------------------------------------
FRASES_INSIGHTS = {
    'insight_bici_dominante': ("Bici-dependencia", [
        "El ciclismo se llevó el {pct_b} del tiempo del club. La bici sigue siendo el hijo favorito; el agua y el asfalto esperan su turno.",
        "{pct_b} del volumen total fue sobre la bicicleta. Si le quitamos las bicis a este equipo, el reporte cabría en una servilleta.",
        "Semana con sello de pedal: {pct_b} de las horas fueron de ciclismo. Natación ({pct_n}) y trote ({pct_r}) quedaron de teloneros.",
        "La bici dominó el registro con {pct_b} del tiempo. Equilibrar las tres disciplinas sigue siendo la tarea pendiente.",
    ]),
    'insight_distribucion': ("Distribución del entrenamiento", [
        "El tiempo del club se repartió en {pct_n} natación, {pct_b} ciclismo y {pct_r} trote.",
        "Reparto de la semana: {pct_b} bici, {pct_r} trote y {pct_n} agua. Una distribución más pareja que de costumbre.",
        "Natación {pct_n}, ciclismo {pct_b}, trote {pct_r}. Así se movió el club esta semana.",
    ]),
    'insight_volumen_sube': ("Volumen del club", [
        "El club sumó {horas} horas, {var_pct} más que la semana anterior. El motor colectivo aceleró.",
        "Subida de carga: {horas} horas en total, {var_pct} sobre la semana previa. Ojo con recuperar bien.",
        "{horas} horas de entrenamiento del equipo, un alza de {var_pct}. La tendencia va para arriba.",
    ]),
    'insight_volumen_baja': ("Volumen del club", [
        "El club registró {horas} horas, {var_pct} menos que la semana anterior. Semana de descarga o de agenda apretada.",
        "Bajó el volumen colectivo: {horas} horas, una caída de {var_pct}. La próxima semana es para retomar.",
        "{horas} horas en total, {var_pct} bajo la semana previa. El cuerpo agradece el respiro, el plan pide volver.",
    ]),
    'insight_volumen_estable': ("Volumen del club", [
        "El club se mantuvo estable con {horas} horas, en línea con la semana anterior. Constancia colectiva.",
        "{horas} horas de equipo, prácticamente igual que la semana previa. Volumen controlado.",
        "Semana pareja: {horas} horas en total, sin grandes cambios respecto a la anterior.",
    ]),
    'insight_lider_incompleto': ("Detalle a mirar", [
        "{atleta} estuvo en el top 3 de tiempo total, pero sin {faltantes}. El triatlón, por definición, incluye las tres disciplinas.",
        "Gran volumen de {atleta}, aunque {faltantes} no apareció en su semana. Un recordatorio amistoso de que el triatlón tiene tres partes.",
        "{atleta} lideró en horas pero dejó {faltantes} fuera. Volumen hay; falta repartirlo.",
    ]),
    'insight_sin_natacion': ("La deuda del agua", [
        "{n} atletas activos no registraron natación esta semana. La piscina sigue siendo la disciplina más postergada.",
        "La natación quedó fuera para {n} atletas activos. El agua también cuenta el día de la carrera.",
        "{n} atletas entrenaron sin tocar el agua. Vale la pena agendar al menos una sesión de piscina.",
    ]),
    'insight_disciplina_alza': ("Disciplina en alza", [
        "{disciplina} fue la que más creció: {var_pct} más que la semana anterior.",
        "El gran salto de la semana fue en {disciplina}, con un alza de {var_pct} respecto a la previa.",
        "{disciplina} sacó la cara: subió {var_pct} frente a la semana anterior.",
    ]),
    'insight_salto_personal': ("Salto de la semana", [
        "{atleta} entrenó {diff} más que su media histórica. La mayor subida personal del club esta semana.",
        "El mayor salto respecto a su propia media fue de {atleta}: {diff} por encima de lo habitual.",
        "{atleta} superó su propia costumbre con {diff} sobre su media histórica.",
    ]),
    'insight_completos': ("Triatletas completos", [
        "{n} atletas entrenaron las tres disciplinas, frente a {n_prev} la semana anterior.",
        "Esta semana hubo {n} triatletas completos (la anterior fueron {n_prev}).",
        "Las tres disciplinas aparecieron en {n} registros; la semana previa habían sido {n_prev}.",
    ]),
}

# -----------------------------------------------------------------------------
# 3.3 FUNCIÓN PRINCIPAL DE GENERACIÓN DE COMENTARIOS
# -----------------------------------------------------------------------------

def generar_comentario(datos_de_fila, nombre_categoria, rank_posicion,
                       diff_hist_mins=None, destino='grupal'):
    """
    Motor contextual Nivel 2.
    - ESTADO: abre siempre con {atleta} en grupal, segunda persona en individual.
    - TPI: impersonal en grupal, segunda persona en individual. Sin {atleta}.
    - DISCIPLINAS: impersonal en grupal, segunda persona en individual. Sin {atleta}.
    - El nombre del atleta aparece exactamente UNA vez por comentario.
    """
    atleta = str(datos_de_fila.get('Deportista', 'Atleta TYM'))
    tpi_global = datos_de_fila.get('TPI_Global', 0)
    mins_n = datos_de_fila.get('N_Mins_Real', 0)
    mins_b = datos_de_fila.get('B_Mins_Real', 0)
    mins_r = datos_de_fila.get('R_Mins_Real', 0)

    if nombre_categoria == 'Natación':
        tiempo = to_hhmm_display(mins_n)
    elif nombre_categoria == 'Bicicleta':
        tiempo = to_hhmm_display(mins_b)
    elif nombre_categoria == 'Trote':
        tiempo = to_hhmm_display(mins_r)
    else:
        tiempo = to_hhmm_display(datos_de_fila.get('T_Mins_Real', 0))

    estado = clasificar_estado(diff_hist_mins)
    zona = clasificar_zona_tpi(tpi_global)
    contexto_disc, faltantes = clasificar_contexto_disciplinas(mins_n, mins_b, mins_r)
    faltantes_str = ' y '.join(faltantes) if faltantes else ''

    comentarios = []

    # BLOQUE 1: ESTADO — inyecta {atleta} solo aquí (grupal) o usa 2ª persona (individual)
    clave_estado = f'estado_{estado}_{destino}'
    pool_estado = FRASES.get(clave_estado, FRASES.get(f'estado_{estado}_grupal', []))
    if pool_estado:
        frase = obtener_frase_base(clave_estado, pool_estado, atleta=atleta)
        comentarios.append(frase.replace('{atleta}', atleta).replace('{tiempo}', tiempo))

    # BLOQUE 2: TPI — NO reemplaza {atleta} porque las frases no lo contienen
    clave_tpi = f'tpi_{zona}_{destino}'
    pool_tpi = FRASES.get(clave_tpi, FRASES.get(f'tpi_{zona}_grupal', []))
    if pool_tpi:
        frase = obtener_frase_base(clave_tpi, pool_tpi, atleta=atleta)
        comentarios.append(frase.replace('{tiempo}', tiempo))

    # BLOQUE 3: DISCIPLINAS — NO reemplaza {atleta}, solo {faltantes}
    clave_disc = f'{contexto_disc}_{destino}'
    pool_disc = FRASES.get(clave_disc, FRASES.get(f'{contexto_disc}_grupal', []))
    if pool_disc:
        frase = obtener_frase_base(clave_disc, pool_disc, atleta=atleta)
        comentarios.append(
            frase.replace('{tiempo}', tiempo)
                 .replace('{faltantes}', faltantes_str)
        )

    # BLOQUE 4: DISCIPLINA ESPECÍFICA — solo {tiempo}, sin {atleta}
    mapa_disc = {
        'Natación':  f'natacion_{destino}',
        'Bicicleta': f'ciclismo_{destino}',
        'Trote':     f'trote_{destino}'
    }
    if nombre_categoria in mapa_disc:
        clave_especifica = mapa_disc[nombre_categoria]
        pool_esp = FRASES.get(clave_especifica, [])
        if pool_esp:
            frase = obtener_frase_base(clave_especifica, pool_esp, atleta=atleta)
            comentarios.append(frase.replace('{tiempo}', tiempo))

    comentario_final = ' '.join(comentarios)

    # El ícono del puesto (🏆, 🥇, 🏅) lo pone cada sección del reporte, para
    # no duplicar íconos como "🏅 🏆".
    return comentario_final if comentario_final.strip() else f"{atleta} registró actividad esta semana."


    
# *****************************************************************************
# SECCIÓN 4: MOTOR DE CÁLCULO DE ADHERENCIA (TPI - REGLA 4.3)
# *****************************************************************************
# Esta sección es el corazón analítico del sistema. Cruza los datos reales 
# obtenidos de Strava con las metas individuales o globales para calcular el TPI
# (Índice de Rendimiento TYM). Garantiza que no existan valores nulos (0.0%)
# ni errores de división por cero. Ahora implementa un TPI Global Ponderado.

def calcular_kpis_tym(df_real, df_plan, metas_globales):
    """
    Calcula la adherencia al entrenamiento (TPI).
    Implementa la 'Cascada de Metas': Si un atleta no tiene un plan individual
    cargado en el Excel, el sistema utilizará automáticamente las metas globales
    definidas en el panel lateral (Sidebar).
    """
    # 1. Asegurar la existencia de la llave de cruce en los datos reales
    df_real['MatchKey'] = df_real['Deportista'].apply(clean_string)
    
    # 2. Cruce de datos (Merge) con el Plan Individual
    if df_plan is not None and not df_plan.empty:
        # Aseguramos que el plan también tenga su llave de cruce
        # Asumimos que la columna 0 del plan es el nombre del deportista
        nombre_col_plan = df_plan.columns[0]
        df_plan['MatchKey'] = df_plan[nombre_col_plan].apply(clean_string)
        
        # Realizamos un LEFT JOIN para mantener a todos los deportistas reales,
        # incluso si no tienen un plan individual cargado en su fila.
        df_merged = pd.merge(df_real, df_plan, on='MatchKey', how='left', suffixes=('', '_plan'))
    else:
        # Si no se subió el archivo de plan individual, trabajamos directamente con los datos reales
        df_merged = df_real.copy()

    # 3. Función interna para procesar la aritmética fila por fila (Deportista por Deportista)
    def aplicar_logica_tpi_fila(row):
        resultados_kpi = {}
        
        # ---------------------------------------------------------------------
        # --- A. EVALUACIÓN DE NATACIÓN ---
        # ---------------------------------------------------------------------
        # Obtener meta de horas (Cascada: Plan Individual -> Meta Global)
        horas_meta_natacion = row.get('Natacion_Hrs_plan')
        if pd.isna(horas_meta_natacion):
            horas_meta_natacion = metas_globales['N_H']
            
        # Obtener meta de sesiones (Cascada: Plan Individual -> Meta Global)
        sesiones_meta_natacion = row.get('Natacion_Ses_plan')
        if pd.isna(sesiones_meta_natacion):
            sesiones_meta_natacion = metas_globales['N_S']
            
        # Obtener el dato real procesado en la Sección 2
        minutos_reales_natacion = row.get('N_Mins_Real', 0)
        
        # Cálculo de Índices para Natación
        # VCI (Volume Compliance Index): Porcentaje de horas cumplidas respecto al plan
        if horas_meta_natacion > 0:
            vci_natacion = (minutos_reales_natacion / (horas_meta_natacion * 60)) * 100
        else:
            vci_natacion = 0
            
        # SEI (Session Execution Index): Cumplimiento de sesiones
        # Si el atleta entrenó más de 0 minutos y la meta es mayor a 0, asimilamos el 100% de la sesión
        if minutos_reales_natacion > 0 and sesiones_meta_natacion > 0:
            sei_natacion = (100 / sesiones_meta_natacion)
        else:
            sei_natacion = 0
        
        # TPI Natación (Regla temporal: 100% Volumen hasta tener sesiones), tope máximo de 115% de cumplimiento
        tpi_natacion_crudo = vci_natacion
        resultados_kpi['TPI_Natacion'] = min(tpi_natacion_crudo, 115)
        resultados_kpi['Natacion_Plan_Hrs'] = horas_meta_natacion

        # ---------------------------------------------------------------------
        # --- B. EVALUACIÓN DE CICLISMO ---
        # ---------------------------------------------------------------------
        # Obtener meta de horas
        horas_meta_ciclismo = row.get('Ciclismo_Hrs_plan')
        if pd.isna(horas_meta_ciclismo):
            horas_meta_ciclismo = metas_globales['B_H']
            
        # Obtener meta de sesiones
        sesiones_meta_ciclismo = row.get('Ciclismo_Ses_plan')
        if pd.isna(sesiones_meta_ciclismo):
            sesiones_meta_ciclismo = metas_globales['B_S']
            
        # Obtener el dato real procesado
        minutos_reales_ciclismo = row.get('B_Mins_Real', 0)
        
        # Cálculo de Índices para Ciclismo
        if horas_meta_ciclismo > 0:
            vci_ciclismo = (minutos_reales_ciclismo / (horas_meta_ciclismo * 60)) * 100
        else:
            vci_ciclismo = 0
            
        if minutos_reales_ciclismo > 0 and sesiones_meta_ciclismo > 0:
            sei_ciclismo = (100 / sesiones_meta_ciclismo)
        else:
            sei_ciclismo = 0
        
        # TPI Ciclismo (Temporal: 100% Volumen)
        tpi_ciclismo_crudo = vci_ciclismo
        resultados_kpi['TPI_Ciclismo'] = min(tpi_ciclismo_crudo, 115)
        resultados_kpi['Ciclismo_Plan_Hrs'] = horas_meta_ciclismo

        # ---------------------------------------------------------------------
        # --- C. EVALUACIÓN DE TROTE ---
        # ---------------------------------------------------------------------
        # Obtener meta de horas
        horas_meta_trote = row.get('Trote_Hrs_plan')
        if pd.isna(horas_meta_trote):
            horas_meta_trote = metas_globales['T_H']
            
        # Obtener meta de sesiones
        sesiones_meta_trote = row.get('Trote_Ses_plan')
        if pd.isna(sesiones_meta_trote):
            sesiones_meta_trote = metas_globales['T_S']
            
        # Obtener el dato real procesado
        minutos_reales_trote = row.get('R_Mins_Real', 0)
        
        # Cálculo de Índices para Trote
        if horas_meta_trote > 0:
            vci_trote = (minutos_reales_trote / (horas_meta_trote * 60)) * 100
        else:
            vci_trote = 0
            
        if minutos_reales_trote > 0 and sesiones_meta_trote > 0:
            sei_trote = (100 / sesiones_meta_trote)
        else:
            sei_trote = 0
        
        # TPI Trote (Temporal: 100% Volumen)
        tpi_trote_crudo = vci_trote
        resultados_kpi['TPI_Trote'] = min(tpi_trote_crudo, 115)
        resultados_kpi['Trote_Plan_Hrs'] = horas_meta_trote

        # ---------------------------------------------------------------------
        # --- D. CÁLCULO DE INDICADORES GLOBALES DEL DEPORTISTA ---
        # ---------------------------------------------------------------------
        # CÁLCULO DEL TPI GLOBAL PONDERADO
        # Calculamos el peso relativo de cada disciplina dentro del plan total semanal
        total_horas_plan = horas_meta_natacion + horas_meta_ciclismo + horas_meta_trote
        
        if total_horas_plan > 0:
            peso_n = horas_meta_natacion / total_horas_plan
            peso_b = horas_meta_ciclismo / total_horas_plan
            peso_r = horas_meta_trote / total_horas_plan
            
            # El TPI Global ahora es la suma de los éxitos multiplicados por el peso de su disciplina
            resultados_kpi['TPI_Global'] = (
                (resultados_kpi['TPI_Natacion'] * peso_n) +
                (resultados_kpi['TPI_Ciclismo'] * peso_b) +
                (resultados_kpi['TPI_Trote'] * peso_r)
            )
        else:
            # Fallback de seguridad en caso de que el plan total sea 0 horas
            resultados_kpi['TPI_Global'] = 0.0
        
        # Validación Estricta de "Triatleta Completo"
        # Debe registrar estrictamente más de 0 minutos en las TRES disciplinas.
        # Esto soluciona de raíz el fallo del Word donde reportaba "0 Triatletas Completos".
        if (minutos_reales_natacion > 0) and (minutos_reales_ciclismo > 0) and (minutos_reales_trote > 0):
            resultados_kpi['Es_Completo'] = True
        else:
            resultados_kpi['Es_Completo'] = False
        
        # Retornamos los cálculos transformados en una Serie de Pandas
        return pd.Series(resultados_kpi)

    # 4. Ejecución del motor: Aplicamos la lógica fila por fila a todos los deportistas
    df_resultados_kpi = df_merged.apply(aplicar_logica_tpi_fila, axis=1)
    
    # 5. Concatenación: Unimos los datos reales (Strava) con los KPI recién calculados
    df_final_procesado = pd.concat([df_merged, df_resultados_kpi], axis=1)
    
    return df_final_procesado
    


# *****************************************************************************
# SECCIÓN 5: MOTOR DE PERSISTENCIA Y ACTUALIZACIÓN DEL MAESTRO
# *****************************************************************************
# Esta sección actualiza el libro Excel Histórico (el Maestro) con la semana
# procesada:
# - La semana la define la fecha (semana vencida), no un contador. Si la
#   semana ya existe en el Maestro, se REEMPLAZA (corrección / nueva versión).
# - Los tiempos se guardan como duraciones reales de Excel ([h]:mm), que se
#   pueden sumar y graficar.
# - 'Promedio' es la media de las semanas con actividad (> 0).
# - Se quitan filas basura y se fusionan atletas duplicados.
# - La hoja 'CV' guarda el coeficiente de variación real entre natación,
#   ciclismo y trote; el TPI vive en 'Histórico_TPI'.
# - 'Records_Club' guarda la mejor marca de cada métrica y la marca anterior,
#   para poder corregir una semana sin perder el récord previo.
# - 'Registro_Semanas' guarda las fechas y la versión de cada semana.

MESES_ES = {
    1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril', 5: 'Mayo', 6: 'Junio',
    7: 'Julio', 8: 'Agosto', 9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
}

# (nombre_a_mostrar, columna_en_df_semana_actual, tipo_de_dato)
# tipo_de_dato: 'tiempo' (HH:MM) | 'km' | 'kmh' | 'm'
# El TPI Global ya no tiene récord: tiene tope de 115% y muchos atletas lo
# alcanzan, así que el "récord" quedaba para siempre en el primero que llegó.
METRICAS_RECORD = [
    ('Tiempo Total', 'T_Mins_Real', 'tiempo'),
    ('Tiempo Natación', 'N_Mins_Real', 'tiempo'),
    ('Tiempo Ciclismo', 'B_Mins_Real', 'tiempo'),
    ('Tiempo Trote', 'R_Mins_Real', 'tiempo'),
    ('Distancia Natación', 'N_Km_Real', 'km'),
    ('Distancia Ciclismo', 'B_Km_Real', 'km'),
    ('Distancia Trote', 'R_Km_Real', 'km'),
    ('Salida Más Larga Ciclismo', 'B_Salida_Mas_Larga_Km', 'km'),
    ('Salida Más Larga Trote', 'R_Salida_Mas_Larga_Km', 'km'),
    ('Velocidad Promedio Ciclismo', 'B_Vel_Prom_Kmh', 'kmh'),
    ('Velocidad Promedio Trote', 'R_Vel_Prom_Kmh', 'kmh'),
    ('Velocidad Máxima Ciclismo', 'B_Vel_Max_Kmh', 'kmh'),
    ('Velocidad Máxima Trote', 'R_Vel_Max_Kmh', 'kmh'),
    ('Desnivel Ciclismo', 'B_Desnivel_M', 'm'),
    ('Desnivel Trote', 'R_Desnivel_M', 'm'),
]

COLUMNAS_RECORD = [
    'Métrica', 'Récord', 'Valor_Numerico', 'Deportista', 'Fecha', 'Semana_Record',
    'Récord_Anterior', 'Valor_Anterior', 'Deportista_Anterior', 'Fecha_Anterior', 'Semana_Anterior',
]

# Hojas históricas que se actualizan con la semana: nombre normalizado -> (columna, tipo)
#   'tiempo'     -> minutos, se guarda como duración de Excel [h]:mm
#   'porcentaje' -> TPI, se guarda como fracción (0-1.15) con 2 decimales
#   'numero'     -> km, km/h, metros de desnivel: número con 2 decimales
MAPEO_HOJAS_A_DATOS = {
    'TIEMPO TOTAL': ('T_Mins_Real', 'tiempo'),
    'NATACION': ('N_Mins_Real', 'tiempo'),
    'BICICLETA': ('B_Mins_Real', 'tiempo'),
    'CICLISMO': ('B_Mins_Real', 'tiempo'),
    'TROTE': ('R_Mins_Real', 'tiempo'),
    'RUNNING': ('R_Mins_Real', 'tiempo'),
    'HISTORICO_TPI': ('TPI_Global', 'porcentaje'),
    'HISTORICOTPI': ('TPI_Global', 'porcentaje'),
    'DISTANCIA_NATACION': ('N_Km_Real', 'numero'),
    'DISTANCIA_CICLISMO': ('B_Km_Real', 'numero'),
    'DISTANCIA_TROTE': ('R_Km_Real', 'numero'),
    'SALIDA_MAS_LARGA_CICLISMO': ('B_Salida_Mas_Larga_Km', 'numero'),
    'SALIDA_MAS_LARGA_TROTE': ('R_Salida_Mas_Larga_Km', 'numero'),
    'VELOCIDAD_PROM_CICLISMO': ('B_Vel_Prom_Kmh', 'numero'),
    'VELOCIDAD_PROM_TROTE': ('R_Vel_Prom_Kmh', 'numero'),
    'VELOCIDAD_MAX_CICLISMO': ('B_Vel_Max_Kmh', 'numero'),
    'VELOCIDAD_MAX_TROTE': ('R_Vel_Max_Kmh', 'numero'),
    'DESNIVEL_CICLISMO': ('B_Desnivel_M', 'numero'),
    'DESNIVEL_TROTE': ('R_Desnivel_M', 'numero'),
}

HOJAS_METRICAS_NUEVAS = [
    ('Distancia_Natación', 'N_Km_Real'),
    ('Distancia_Ciclismo', 'B_Km_Real'),
    ('Distancia_Trote', 'R_Km_Real'),
    ('Salida_Mas_Larga_Ciclismo', 'B_Salida_Mas_Larga_Km'),
    ('Salida_Mas_Larga_Trote', 'R_Salida_Mas_Larga_Km'),
    ('Velocidad_Prom_Ciclismo', 'B_Vel_Prom_Kmh'),
    ('Velocidad_Prom_Trote', 'R_Vel_Prom_Kmh'),
    ('Velocidad_Max_Ciclismo', 'B_Vel_Max_Kmh'),
    ('Velocidad_Max_Trote', 'R_Vel_Max_Kmh'),
    ('Desnivel_Ciclismo', 'B_Desnivel_M'),
    ('Desnivel_Trote', 'R_Desnivel_M'),
]

# Columnas de tiempo en las hojas semanales ("Sem 50")
COLUMNAS_TIEMPO_HOJA_SEMANAL = ['Natación', 'Bicicleta', 'Trote', 'Tiempo Total']

HOJA_REGISTRO_SEMANAS = 'Registro_Semanas'
HOJA_SISTEMA = '_Sistema'
HOJA_CV = 'CV'
HOJA_TPI = 'Histórico_TPI'

# Orden de las pestañas en el Maestro
ORDEN_JERARQUIA = [
    'NUMEROS DE SEMANA', 'NUMERO DE SEMANA', 'SEMANAS', 'CALENDARIO',
    'REGISTRO_SEMANAS',
    'TIEMPO TOTAL',
    'NATACION',
    'BICICLETA', 'CICLISMO',
    'TROTE', 'RUNNING',
    'CV',
    'HISTORICO_TPI', 'HISTORICOTPI',
    'KPI_ADHERENCIA_TPI',
    'DISTANCIA_NATACION', 'DISTANCIA_CICLISMO', 'DISTANCIA_TROTE',
    'SALIDA_MAS_LARGA_CICLISMO', 'SALIDA_MAS_LARGA_TROTE',
    'VELOCIDAD_PROM_CICLISMO', 'VELOCIDAD_PROM_TROTE',
    'VELOCIDAD_MAX_CICLISMO', 'VELOCIDAD_MAX_TROTE',
    'DESNIVEL_CICLISMO', 'DESNIVEL_TROTE',
    'RECORDS_CLUB',
]


# -----------------------------------------------------------------------------
# 5.1 UTILIDADES GENERALES DEL MAESTRO
# -----------------------------------------------------------------------------
def formatear_valor_record(valor, tipo):
    if tipo == 'tiempo':
        return to_hhmm_display(valor)
    if tipo == 'porcentaje':
        return f"{valor:.1f}%"
    if tipo == 'km':
        return f"{valor:.1f} km".replace('.', ',')
    if tipo == 'kmh':
        return f"{valor:.1f} km/h".replace('.', ',')
    if tipo == 'm':
        return f"{round(valor)} m"
    return round(float(valor), 2)


def fecha_en_texto(fecha):
    return f"{fecha.day} de {MESES_ES[fecha.month].lower()} de {fecha.year}"


def buscar_hoja(dict_dfs, nombre):
    """Devuelve (nombre_real, df) de la hoja cuyo nombre normalizado coincide, o (None, None)."""
    buscado = clean_string(nombre)
    sinonimos = [{'BICICLETA', 'CICLISMO'}, {'TROTE', 'RUNNING'}, {'HISTORICO_TPI', 'HISTORICOTPI'}]
    for nombre_real, df in dict_dfs.items():
        clave = clean_string(nombre_real)
        if clave == buscado or any(buscado in grupo and clave in grupo for grupo in sinonimos):
            return nombre_real, df
    return None, None


def columna_identidad(df):
    for candidata in ('Nombre', 'Deportista', 'Nombre del Deportista'):
        if candidata in df.columns:
            return candidata
    return df.columns[0]


def columnas_semana(df, excluir=None):
    columnas = [c for c in df.columns if es_columna_semana(c)]
    if excluir is not None:
        columnas = [c for c in columnas if str(c).strip() != str(excluir)]
    return sorted(columnas, key=clave_orden)


def minutos_a_duracion(serie_minutos):
    """Serie de minutos -> duraciones de Pandas (se escriben como [h]:mm en Excel)."""
    minutos = pd.to_numeric(serie_minutos, errors='coerce').fillna(0).round().astype(int)
    return pd.to_timedelta(minutos, unit='m')


def promedio_semanas_activas(df, columnas):
    """Promedio por fila considerando solo las semanas con valor > 0 (0 si no hay ninguna)."""
    if not columnas:
        return pd.Series(0.0, index=df.index)
    valores = df[columnas].apply(pd.to_numeric, errors='coerce')
    return valores.where(valores > 0).mean(axis=1).fillna(0.0)


def leer_hoja_sistema(dict_dfs):
    _, df = buscar_hoja(dict_dfs, HOJA_SISTEMA)
    if df is None or not {'Clave', 'Valor'}.issubset(df.columns):
        return {}
    return {str(k): str(v) for k, v in zip(df['Clave'], df['Valor'])}


def escribir_hoja_sistema(dict_dfs, valores):
    nombre_real, _ = buscar_hoja(dict_dfs, HOJA_SISTEMA)
    if nombre_real is not None:
        del dict_dfs[nombre_real]
    dict_dfs[HOJA_SISTEMA] = pd.DataFrame({'Clave': list(valores.keys()), 'Valor': list(valores.values())})


# -----------------------------------------------------------------------------
# 5.2 NORMALIZACIÓN DE HOJAS HISTÓRICAS (TIEMPO / TPI / MÉTRICAS)
# -----------------------------------------------------------------------------
def normalizar_hoja_historica(df_hoja, tipo_dato, nombre_hoja, registro_fusiones, excluir_columna=None):
    """
    Deja una hoja histórica lista para operar:
    - columnas de semana como números (minutos para tiempos),
    - sin filas basura (nombre vacío o "0"),
    - una sola fila por atleta (los duplicados se fusionan semana a semana,
      quedándose con el valor mayor, que es el que traía el dato real).
    Devuelve (df con columna 'MatchKey', nombre de la columna de identidad).
    """
    df = df_hoja.copy()
    columnas_descartar = [c for c in df.columns
                          if str(c) == 'MatchKey' or str(c).endswith('_x') or str(c).endswith('_y')
                          or str(c).startswith('Unnamed')
                          or (excluir_columna is not None and str(c).strip() == str(excluir_columna))]
    df = df.drop(columns=columnas_descartar)
    col_id = columna_identidad(df)

    for col in columnas_semana(df):
        if tipo_dato == 'tiempo':
            df[col] = df[col].apply(to_mins)
        else:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0).round(2)

    df['MatchKey'] = df[col_id].apply(clean_string)
    df = df[~df['MatchKey'].isin(LLAVES_BASURA)].copy()

    if df['MatchKey'].duplicated().any():
        cols_sem = columnas_semana(df)
        filas = []
        for _, grupo in df.groupby('MatchKey', sort=False):
            if len(grupo) == 1:
                filas.append(grupo.iloc[0])
                continue
            actividad = grupo[cols_sem].sum(axis=1) if cols_sem else pd.Series(0, index=grupo.index)
            fila_base = grupo.loc[actividad.idxmax()].copy()
            for col in cols_sem:
                fila_base[col] = grupo[col].max()
            filas.append(fila_base)
            registro_fusiones.append({
                'Hoja': nombre_hoja,
                'Filas fusionadas': ' + '.join(grupo[col_id].astype(str)),
                'Queda como': str(fila_base[col_id]),
            })
        df = pd.DataFrame(filas)

    return df.reset_index(drop=True), col_id


def finalizar_hoja_historica(df, tipo_dato, col_id):
    """Ordena semanas, recalcula Promedio / Tiempo Acumulado / Posición y da formato final."""
    cols_sem = columnas_semana(df)
    for col in cols_sem:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0)

    columnas_fijas = [c for c in df.columns if not es_columna_semana(c) and c != 'MatchKey']
    df = df[columnas_fijas + cols_sem].copy()

    if tipo_dato == 'tiempo':
        if 'Tiempo Acumulado' in df.columns:
            df['Tiempo Acumulado'] = df[cols_sem].sum(axis=1) if cols_sem else 0
        if 'Promedio' in df.columns:
            df['Promedio'] = promedio_semanas_activas(df, cols_sem)
        if 'Posición' in df.columns:
            base_ranking = df['Tiempo Acumulado'] if 'Tiempo Acumulado' in df.columns else df[cols_sem].sum(axis=1)
            df['Posición'] = base_ranking.rank(ascending=False, method='min').astype(int)
        for col in cols_sem + [c for c in ('Tiempo Acumulado', 'Promedio') if c in df.columns]:
            df[col] = minutos_a_duracion(df[col])
    else:
        if 'Promedio' in df.columns:
            df['Promedio'] = promedio_semanas_activas(df, cols_sem).round(2)

    df[col_id] = df[col_id].astype(str)
    return df.reset_index(drop=True)


# -----------------------------------------------------------------------------
# 5.3 HOJA CV (COEFICIENTE DE VARIACIÓN REAL) Y MIGRACIÓN DEL TPI
# -----------------------------------------------------------------------------
def migrar_tpi_desde_cv(dict_dfs, registro_fusiones):
    """
    Hasta ahora la hoja 'CV' guardaba el TPI. Antes de reconstruirla, las
    semanas que solo están en 'CV' (las primeras de la temporada) se copian a
    'Histórico_TPI' para no perder ese historial. Se hace una sola vez.
    """
    sistema = leer_hoja_sistema(dict_dfs)
    if sistema.get('cv_reconstruido') == 'si':
        return
    nombre_cv, df_cv = buscar_hoja(dict_dfs, HOJA_CV)
    nombre_tpi, df_tpi = buscar_hoja(dict_dfs, HOJA_TPI)
    if df_cv is None or df_tpi is None:
        return

    cv_norm, _ = normalizar_hoja_historica(df_cv, 'porcentaje', nombre_cv, [])
    tpi_norm, col_id_tpi = normalizar_hoja_historica(df_tpi, 'porcentaje', nombre_tpi, registro_fusiones)
    columnas_faltantes = [c for c in columnas_semana(cv_norm) if c not in tpi_norm.columns]
    if not columnas_faltantes:
        return

    tpi_norm = pd.merge(tpi_norm, cv_norm[['MatchKey'] + columnas_faltantes], on='MatchKey', how='left')
    for col in columnas_faltantes:
        tpi_norm[col] = tpi_norm[col].fillna(0.0)
    dict_dfs[nombre_tpi] = finalizar_hoja_historica(tpi_norm, 'porcentaje', col_id_tpi)


def reconstruir_hoja_cv(dict_dfs):
    """
    Recalcula la hoja 'CV' completa desde las hojas de Natación, Ciclismo y
    Trote: CV = desviación estándar / promedio de los minutos de las tres
    disciplinas. 0 = equilibrio perfecto; mientras más alto, más desbalance.
    Solo se calcula en las semanas en que el atleta hizo las tres
    disciplinas (las demás quedan vacías).
    """
    hojas = {}
    for disciplina in ('NATACION', 'BICICLETA', 'TROTE'):
        _, df = buscar_hoja(dict_dfs, disciplina)
        if df is None:
            return
        df = df.copy()
        df['MatchKey'] = df[columna_identidad(df)].apply(clean_string)
        df = df[~df['MatchKey'].isin(LLAVES_BASURA)].drop_duplicates('MatchKey')
        hojas[disciplina] = df

    _, df_total = buscar_hoja(dict_dfs, 'TIEMPO TOTAL')
    df_base = df_total if df_total is not None else hojas['NATACION']
    nombres = {}
    for df in [df_base] + list(hojas.values()):
        col_id = columna_identidad(df)
        for nombre in df[col_id]:
            llave = clean_string(nombre)
            if llave not in LLAVES_BASURA and llave not in nombres:
                nombres[llave] = str(nombre)

    semanas_comunes = set(columnas_semana(hojas['NATACION']))
    semanas_comunes &= set(columnas_semana(hojas['BICICLETA']))
    semanas_comunes &= set(columnas_semana(hojas['TROTE']))
    semanas_ordenadas = sorted(semanas_comunes, key=clave_orden)

    indices = {d: df.set_index('MatchKey') for d, df in hojas.items()}
    filas = []
    for llave, nombre in nombres.items():
        fila = {'Nombre': nombre}
        for semana in semanas_ordenadas:
            minutos = []
            for disciplina in ('NATACION', 'BICICLETA', 'TROTE'):
                tabla = indices[disciplina]
                valor = tabla.at[llave, semana] if llave in tabla.index else 0
                minutos.append(to_mins(valor))
            if all(m > 0 for m in minutos):
                fila[semana] = round(float(np.std(minutos) / np.mean(minutos)), 2)
            else:
                fila[semana] = np.nan
        filas.append(fila)

    df_cv = pd.DataFrame(filas, columns=['Nombre'] + semanas_ordenadas)
    df_cv.insert(1, 'Promedio', df_cv[semanas_ordenadas].mean(axis=1).round(2) if semanas_ordenadas else np.nan)
    df_cv.insert(0, 'Posición', df_cv['Promedio'].rank(ascending=True, method='min').astype('Int64'))

    nombre_cv, _ = buscar_hoja(dict_dfs, HOJA_CV)
    dict_dfs[nombre_cv or HOJA_CV] = df_cv


# -----------------------------------------------------------------------------
# 5.4 HOJA DE RÉCORDS DEL CLUB
# -----------------------------------------------------------------------------
def _valor_o_none(valor):
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    return valor


def actualizar_hoja_records(dict_dfs_originales, df_semana_actual, etiqueta_semana, fecha_record):
    """
    Mantiene la hoja 'Records_Club': la mejor marca histórica de cada métrica,
    con el atleta, la fecha y la semana en que se logró, más la marca anterior.

    Guardar la marca anterior permite CORREGIR una semana: si el récord
    vigente se estableció en la misma semana que se está reprocesando, se
    compara contra la marca anterior (no contra el valor de la versión
    equivocada).
    """
    _, hoja_existente = buscar_hoja(dict_dfs_originales, 'Records_Club')

    registros_previos = {}
    if hoja_existente is not None:
        for _, fila in hoja_existente.iterrows():
            registros_previos[fila.get('Métrica')] = {c: _valor_o_none(fila.get(c)) for c in COLUMNAS_RECORD}

    def marca_anterior_de(registro):
        if registro is None or _valor_o_none(registro.get('Valor_Anterior')) is None:
            return None
        return {
            'Récord': registro.get('Récord_Anterior'), 'Valor_Numerico': registro.get('Valor_Anterior'),
            'Deportista': registro.get('Deportista_Anterior'), 'Fecha': registro.get('Fecha_Anterior'),
            'Semana_Record': registro.get('Semana_Anterior'),
        }

    def fila_record(nombre_metrica, vigente, anterior):
        fila = {c: None for c in COLUMNAS_RECORD}
        fila['Métrica'] = nombre_metrica
        for c in ('Récord', 'Valor_Numerico', 'Deportista', 'Fecha', 'Semana_Record'):
            fila[c] = vigente.get(c)
        if anterior is not None:
            fila['Récord_Anterior'] = anterior.get('Récord')
            fila['Valor_Anterior'] = anterior.get('Valor_Numerico')
            fila['Deportista_Anterior'] = anterior.get('Deportista')
            fila['Fecha_Anterior'] = anterior.get('Fecha')
            fila['Semana_Anterior'] = anterior.get('Semana_Record')
        return fila

    filas_finales = []
    for nombre_metrica, columna, tipo in METRICAS_RECORD:
        record_previo = registros_previos.get(nombre_metrica)

        # Marca a superar: si el récord vigente es de esta misma semana
        # (reproceso), la referencia es la marca anterior.
        if record_previo is not None and str(record_previo.get('Semana_Record')) == str(etiqueta_semana):
            referencia = marca_anterior_de(record_previo)
        else:
            referencia = record_previo

        if columna not in df_semana_actual.columns:
            if record_previo is not None:
                filas_finales.append(fila_record(nombre_metrica, record_previo, marca_anterior_de(record_previo)))
            continue

        serie_semana = pd.to_numeric(df_semana_actual[columna], errors='coerce').fillna(0)
        serie_semana_positiva = serie_semana[serie_semana > 0]

        valor_referencia = _valor_o_none(referencia.get('Valor_Numerico')) if referencia else None
        if valor_referencia is not None:
            valor_referencia = pd.to_numeric(valor_referencia, errors='coerce')
            valor_referencia = None if pd.isna(valor_referencia) else float(valor_referencia)

        if not serie_semana_positiva.empty:
            idx_max = serie_semana_positiva.idxmax()
            valor_max_semana = float(serie_semana_positiva.loc[idx_max])
            if valor_referencia is None or valor_max_semana > valor_referencia:
                nuevo = {
                    'Récord': formatear_valor_record(valor_max_semana, tipo),
                    'Valor_Numerico': round(valor_max_semana, 4),
                    'Deportista': df_semana_actual.loc[idx_max, 'Deportista'],
                    'Fecha': fecha_record,
                    'Semana_Record': etiqueta_semana,
                }
                filas_finales.append(fila_record(nombre_metrica, nuevo, referencia))
                continue

        if referencia is not None:
            filas_finales.append(fila_record(nombre_metrica, referencia, marca_anterior_de(referencia)))
        # Si no hay valor esta semana y tampoco había récord previo, todavía no
        # hay récord para esa métrica: no se agrega fila (evita mostrar un 0 falso).

    return pd.DataFrame(filas_finales, columns=COLUMNAS_RECORD)


# -----------------------------------------------------------------------------
# 5.5 REGISTRO DE SEMANAS (FECHAS Y VERSIONES)
# -----------------------------------------------------------------------------
def semana_existe_en_maestro(dict_dfs, etiqueta_semana):
    """True si la etiqueta ya aparece como hoja o como columna en el Maestro."""
    for nombre_hoja, df in dict_dfs.items():
        if str(nombre_hoja).strip() == etiqueta_semana:
            return True
        if any(str(c).strip() == etiqueta_semana for c in df.columns):
            return True
    return False


def info_version_semana(dict_dfs, etiqueta_semana):
    """
    Devuelve (version_actual, fila_registro) de la semana en el Maestro.
    version_actual = 0 si la semana no existe; si existe pero no tiene
    registro (semanas antiguas) se considera versión 1.
    """
    _, df_registro = buscar_hoja(dict_dfs, HOJA_REGISTRO_SEMANAS)
    if df_registro is not None and 'Semana' in df_registro.columns:
        filas = df_registro[df_registro['Semana'].astype(str).str.strip() == etiqueta_semana]
        if not filas.empty:
            fila = filas.iloc[-1]
            version = pd.to_numeric(fila.get('Versión'), errors='coerce')
            return (int(version) if pd.notna(version) else 1), fila
    if semana_existe_en_maestro(dict_dfs, etiqueta_semana):
        return 1, None
    return 0, None


def actualizar_registro_semanas(dict_dfs, info_semana, fuente, version_actual=None):
    """`version_actual` debe medirse en el Maestro ANTES de agregar la semana."""
    etiqueta = info_semana['etiqueta']
    if version_actual is None:
        version_actual, _ = info_version_semana(dict_dfs, etiqueta)
    nombre_real, df_registro = buscar_hoja(dict_dfs, HOJA_REGISTRO_SEMANAS)
    columnas = ['Semana', 'Desde', 'Hasta', 'Versión', 'Procesado el', 'Fuente']
    if df_registro is None or 'Semana' not in df_registro.columns:
        df_registro = pd.DataFrame(columns=columnas)
    df_registro = df_registro[df_registro['Semana'].astype(str).str.strip() != etiqueta]
    ahora = datetime.now(semanas.TZ_CHILE)
    nueva = pd.DataFrame([{
        'Semana': etiqueta,
        'Desde': info_semana['lunes'].strftime('%d-%m-%Y'),
        'Hasta': info_semana['domingo'].strftime('%d-%m-%Y'),
        'Versión': version_actual + 1,
        'Procesado el': ahora.strftime('%d-%m-%Y %H:%M'),
        'Fuente': fuente,
    }], columns=columnas)
    df_registro = pd.concat([df_registro, nueva], ignore_index=True)
    df_registro = df_registro.iloc[sorted(range(len(df_registro)),
                                          key=lambda i: clave_orden(df_registro['Semana'].iloc[i]),
                                          reverse=True)].reset_index(drop=True)
    if nombre_real is not None:
        del dict_dfs[nombre_real]
    dict_dfs[HOJA_REGISTRO_SEMANAS] = df_registro


# -----------------------------------------------------------------------------
# 5.6 ACTUALIZACIÓN PRINCIPAL DEL MAESTRO
# -----------------------------------------------------------------------------
def ordenar_pestanas(dict_dfs):
    """Hojas de trabajo en el orden del club, luego semanas (más reciente primero), luego el resto."""
    claves_base, claves_semanas, claves_otras = [], [], []
    for clave_real in dict_dfs.keys():
        clave_limpia = clean_string(clave_real)
        if es_columna_semana(clave_real):
            claves_semanas.append(clave_real)
        elif clave_limpia in ORDEN_JERARQUIA:
            claves_base.append((ORDEN_JERARQUIA.index(clave_limpia), clave_real))
        else:
            claves_otras.append(clave_real)
    claves_base.sort(key=lambda x: x[0])
    claves_semanas.sort(key=clave_orden, reverse=True)
    # Las hojas internas (que empiezan con "_") van al final
    claves_otras.sort(key=lambda k: str(k).startswith('_'))
    orden = [c for _, c in claves_base] + claves_semanas + claves_otras
    return {c: dict_dfs[c] for c in orden}


def recalcular_hojas_derivadas(dict_dfs, registro_fusiones, excluir_columna=None):
    """
    Normaliza todas las hojas históricas (tiempos, TPI, métricas), recalcula
    promedios y posiciones, y reconstruye la hoja CV. Se usa tanto al
    procesar una semana como al renombrar o borrar semanas del Maestro.
    """
    # Antes de reconstruir CV, rescatar el TPI que aún viva solo en esa hoja
    migrar_tpi_desde_cv(dict_dfs, registro_fusiones)
    for nombre_hoja in list(dict_dfs.keys()):
        clave = clean_string(nombre_hoja)
        if clave in MAPEO_HOJAS_A_DATOS:
            _, tipo_dato = MAPEO_HOJAS_A_DATOS[clave]
            df_norm, col_id = normalizar_hoja_historica(
                dict_dfs[nombre_hoja], tipo_dato, nombre_hoja, registro_fusiones, excluir_columna)
            dict_dfs[nombre_hoja] = finalizar_hoja_historica(df_norm, tipo_dato, col_id)
        elif es_columna_semana(nombre_hoja):
            df_sem = dict_dfs[nombre_hoja].copy()
            for col in COLUMNAS_TIEMPO_HOJA_SEMANAL:
                if col in df_sem.columns:
                    df_sem[col] = minutos_a_duracion(df_sem[col].apply(to_mins))
            dict_dfs[nombre_hoja] = df_sem

    reconstruir_hoja_cv(dict_dfs)
    sistema = leer_hoja_sistema(dict_dfs)
    sistema['cv_reconstruido'] = 'si'
    escribir_hoja_sistema(dict_dfs, sistema)


def actualizar_maestro_tym(dict_dfs_originales, df_semana_actual, info_semana, fuente='Excel manual', registro_fusiones=None):
    """
    Devuelve una copia del Maestro con la semana `info_semana['etiqueta']`
    agregada o REEMPLAZADA (si ya existía). No modifica el diccionario original.
    """
    if registro_fusiones is None:
        registro_fusiones = []
    etiqueta_semana = info_semana['etiqueta']
    dict_dfs = {nombre: df.copy() for nombre, df in dict_dfs_originales.items()}

    # --- 0. Si la semana ya existe, se borra antes (corrección / nueva versión) ---
    for nombre_hoja in list(dict_dfs.keys()):
        if str(nombre_hoja).strip() == etiqueta_semana:
            del dict_dfs[nombre_hoja]

    # --- 1. Mover el TPI antiguo de la hoja CV a Histórico_TPI (una sola vez) ---
    if buscar_hoja(dict_dfs, HOJA_TPI)[1] is None:
        dict_dfs[HOJA_TPI] = pd.DataFrame({'Deportista': df_semana_actual['Deportista']})
    migrar_tpi_desde_cv(dict_dfs, registro_fusiones)

    # --- 2. Crear las hojas de métricas nuevas si esta semana trae esos datos ---
    for nombre_hoja_bonito, columna_datos in HOJAS_METRICAS_NUEVAS:
        if columna_datos not in df_semana_actual.columns:
            continue
        if buscar_hoja(dict_dfs, nombre_hoja_bonito)[1] is not None:
            continue
        dict_dfs[nombre_hoja_bonito] = pd.DataFrame({'Deportista': df_semana_actual['Deportista'], 'Promedio': 0.0})

    # --- 3. Agregar la columna de la semana a cada hoja histórica ---
    mapeo_nombres_nuevos = df_semana_actual.drop_duplicates('MatchKey').set_index('MatchKey')['Deportista'].to_dict()
    for nombre_hoja in list(dict_dfs.keys()):
        clave = clean_string(nombre_hoja)
        if clave not in MAPEO_HOJAS_A_DATOS:
            continue
        columna_datos, tipo_dato = MAPEO_HOJAS_A_DATOS[clave]
        if columna_datos not in df_semana_actual.columns:
            continue

        df_hist, col_id = normalizar_hoja_historica(
            dict_dfs[nombre_hoja], tipo_dato, nombre_hoja, registro_fusiones, excluir_columna=etiqueta_semana)

        df_novedad = df_semana_actual[['MatchKey', columna_datos]].drop_duplicates('MatchKey').copy()
        if tipo_dato == 'tiempo':
            df_novedad[etiqueta_semana] = pd.to_numeric(df_novedad[columna_datos], errors='coerce').fillna(0)
        elif tipo_dato == 'porcentaje':
            df_novedad[etiqueta_semana] = (pd.to_numeric(df_novedad[columna_datos], errors='coerce').fillna(0) / 100.0).round(2)
        else:
            df_novedad[etiqueta_semana] = pd.to_numeric(df_novedad[columna_datos], errors='coerce').fillna(0.0).round(2)

        df_act = pd.merge(df_hist, df_novedad[['MatchKey', etiqueta_semana]], on='MatchKey', how='outer')
        mask_nuevos = df_act[col_id].isna()
        df_act.loc[mask_nuevos, col_id] = df_act.loc[mask_nuevos, 'MatchKey'].map(mapeo_nombres_nuevos)
        for col in columnas_semana(df_act):
            df_act[col] = df_act[col].fillna(0.0)

        dict_dfs[nombre_hoja] = finalizar_hoja_historica(df_act, tipo_dato, col_id)

    # --- 4. Hoja semanal, KPI de adherencia, récords y registro ---
    df_kpi_excel = df_semana_actual[['Deportista', 'TPI_Global', 'TPI_Natacion', 'TPI_Ciclismo', 'TPI_Trote', 'Es_Completo']].copy()
    for col_tpi in ['TPI_Global', 'TPI_Natacion', 'TPI_Ciclismo', 'TPI_Trote']:
        df_kpi_excel[col_tpi] = df_kpi_excel[col_tpi].apply(lambda x: f"{x:.1f}%" if pd.notna(x) else "0.0%")
    df_kpi_excel['Es_Completo'] = df_kpi_excel['Es_Completo'].apply(lambda x: "Sí" if x else "No")
    dict_dfs['KPI_Adherencia_TPI'] = df_kpi_excel.rename(columns={
        'Deportista': 'Nombre del Deportista',
        'TPI_Global': 'Adherencia Global',
        'TPI_Natacion': 'Adherencia Natación',
        'TPI_Ciclismo': 'Adherencia Ciclismo',
        'TPI_Trote': 'Adherencia Trote',
        'Es_Completo': f'Triatleta Completo ({etiqueta_semana})',
    })

    df_hoja_semana = df_semana_actual[['Deportista', 'N_Mins_Real', 'B_Mins_Real', 'R_Mins_Real', 'T_Mins_Real']].copy()
    for col_tiempo in ['N_Mins_Real', 'B_Mins_Real', 'R_Mins_Real', 'T_Mins_Real']:
        df_hoja_semana[col_tiempo] = minutos_a_duracion(df_hoja_semana[col_tiempo])
    dict_dfs[etiqueta_semana] = df_hoja_semana.rename(columns={
        'Deportista': 'Nombre del Deportista',
        'N_Mins_Real': 'Natación',
        'B_Mins_Real': 'Bicicleta',
        'R_Mins_Real': 'Trote',
        'T_Mins_Real': 'Tiempo Total',
    })

    df_records_club = actualizar_hoja_records(
        dict_dfs_originales, df_semana_actual, etiqueta_semana, fecha_en_texto(info_semana['domingo']))
    nombre_records, _ = buscar_hoja(dict_dfs, 'Records_Club')
    if nombre_records is not None:
        del dict_dfs[nombre_records]
    if not df_records_club.empty:
        dict_dfs['Records_Club'] = df_records_club

    version_previa, _ = info_version_semana(dict_dfs_originales, etiqueta_semana)
    actualizar_registro_semanas(dict_dfs, info_semana, fuente, version_previa)

    # --- 5. Hojas semanales antiguas a duraciones, CV real y orden de pestañas ---
    for nombre_hoja in list(dict_dfs.keys()):
        if es_columna_semana(nombre_hoja) and nombre_hoja != etiqueta_semana:
            df_sem = dict_dfs[nombre_hoja].copy()
            for col in COLUMNAS_TIEMPO_HOJA_SEMANAL:
                if col in df_sem.columns:
                    df_sem[col] = minutos_a_duracion(df_sem[col].apply(to_mins))
            dict_dfs[nombre_hoja] = df_sem

    reconstruir_hoja_cv(dict_dfs)
    sistema = leer_hoja_sistema(dict_dfs)
    sistema['cv_reconstruido'] = 'si'
    escribir_hoja_sistema(dict_dfs, sistema)

    return ordenar_pestanas(dict_dfs)


# -----------------------------------------------------------------------------
# 5.7 MANTENIMIENTO: RENOMBRAR O BORRAR UNA SEMANA DEL MAESTRO
# -----------------------------------------------------------------------------
def _renombrar_en_valores(df, columna, origen, destino):
    if columna in df.columns:
        df[columna] = df[columna].apply(lambda v: destino if str(v).strip() == origen else v)
    return df


def renombrar_semana_maestro(dict_dfs_originales, origen, destino):
    """
    Cambia la etiqueta de una semana en todo el Maestro (columnas, hoja
    semanal, registro, récords y memoria de frases). Sirve para corregir
    semanas que quedaron con un número equivocado.
    """
    origen, destino = origen.strip(), destino.strip()
    if not es_columna_semana(origen) or not es_columna_semana(destino):
        raise ValueError("Las etiquetas deben tener el formato 'Sem 50' o 'Sem 01-2027'.")
    if not semana_existe_en_maestro(dict_dfs_originales, origen):
        raise ValueError(f"'{origen}' no existe en el Maestro.")
    if semana_existe_en_maestro(dict_dfs_originales, destino):
        raise ValueError(f"'{destino}' ya existe en el Maestro. Bórrala o renómbrala primero.")

    dict_dfs = {}
    for nombre_hoja, df in dict_dfs_originales.items():
        df = df.copy()
        nuevas_columnas = {}
        for c in df.columns:
            texto = str(c).strip()
            if texto == origen:
                nuevas_columnas[c] = destino
            elif texto.endswith(f"({origen})"):
                nuevas_columnas[c] = texto.replace(f"({origen})", f"({destino})")
        df = df.rename(columns=nuevas_columnas)
        for col in ('Semana', 'Semana_Record', 'Semana_Anterior'):
            df = _renombrar_en_valores(df, col, origen, destino)
        nombre_final = destino if str(nombre_hoja).strip() == origen else nombre_hoja
        dict_dfs[nombre_final] = df

    registro = []
    recalcular_hojas_derivadas(dict_dfs, registro)
    return ordenar_pestanas(dict_dfs)


def borrar_semana_maestro(dict_dfs_originales, etiqueta):
    """
    Elimina una semana de todo el Maestro (columnas, hoja semanal, registro y
    memoria de frases) y recalcula promedios y CV. Los récords que se
    lograron esa semana vuelven a la marca anterior, si existe.
    """
    etiqueta = etiqueta.strip()
    if not semana_existe_en_maestro(dict_dfs_originales, etiqueta):
        raise ValueError(f"'{etiqueta}' no existe en el Maestro.")

    dict_dfs = {}
    for nombre_hoja, df in dict_dfs_originales.items():
        if str(nombre_hoja).strip() == etiqueta:
            continue
        df = df.copy()
        df = df.drop(columns=[c for c in df.columns
                              if str(c).strip() == etiqueta or str(c).strip().endswith(f"({etiqueta})")])
        if clean_string(nombre_hoja) in (clean_string(HOJA_REGISTRO_SEMANAS), clean_string(HOJA_MEMORIA_FRASES)) and 'Semana' in df.columns:
            df = df[df['Semana'].astype(str).str.strip() != etiqueta]
        dict_dfs[nombre_hoja] = df

    nombre_records, df_records = buscar_hoja(dict_dfs, 'Records_Club')
    if df_records is not None and 'Semana_Record' in df_records.columns:
        filas = []
        for _, fila in df_records.iterrows():
            fila = fila.copy()
            if str(fila.get('Semana_Record')).strip() == etiqueta:
                if _valor_o_none(fila.get('Valor_Anterior')) is None:
                    continue
                for actual, anterior in (('Récord', 'Récord_Anterior'), ('Valor_Numerico', 'Valor_Anterior'),
                                         ('Deportista', 'Deportista_Anterior'), ('Fecha', 'Fecha_Anterior'),
                                         ('Semana_Record', 'Semana_Anterior')):
                    fila[actual] = fila.get(anterior)
                    fila[anterior] = None
            filas.append(fila)
        dict_dfs[nombre_records] = pd.DataFrame(filas, columns=df_records.columns)

    registro = []
    recalcular_hojas_derivadas(dict_dfs, registro)
    return ordenar_pestanas(dict_dfs)


# -----------------------------------------------------------------------------
# 5.8 ESCRITURA DEL MAESTRO A EXCEL
# -----------------------------------------------------------------------------
def escribir_maestro_excel(dict_dfs):
    """
    Escribe el Maestro a un archivo Excel en memoria. Las columnas de tiempo
    se guardan como duraciones reales ([h]:mm), que Excel puede sumar,
    promediar y graficar. Las hojas internas ("_...") quedan ocultas.
    """
    buffer_excel = io.BytesIO()
    with pd.ExcelWriter(buffer_excel, engine='xlsxwriter') as writer:
        formato_duracion = writer.book.add_format({'num_format': '[h]:mm'})
        hojas_ocultas = []
        for nombre_hoja, df_hoja in dict_dfs.items():
            df_salida = df_hoja.copy()
            columnas_duracion = []
            for idx, col in enumerate(df_salida.columns):
                if pd.api.types.is_timedelta64_dtype(df_salida[col]):
                    df_salida[col] = df_salida[col].dt.total_seconds() / 86400.0
                    columnas_duracion.append(idx)
            df_salida.to_excel(writer, sheet_name=str(nombre_hoja)[:31], index=False)
            hoja = writer.sheets[str(nombre_hoja)[:31]]
            for idx in columnas_duracion:
                hoja.set_column(idx, idx, 11, formato_duracion)
            if str(nombre_hoja).startswith('_'):
                hojas_ocultas.append(hoja)
        for hoja in hojas_ocultas:
            if len(dict_dfs) > len(hojas_ocultas):
                hoja.hide()
    buffer_excel.seek(0)
    return buffer_excel

# =============================================================================
# FIN DE SECCIÓN 5
# =============================================================================

# *****************************************************************************
# SECCIÓN 6: ORQUESTADOR DE ENTREGABLES (GRÁFICOS, COLORES Y REPORTES)
# *****************************************************************************
# Esta versión mantiene la estructura vertical extendida. Incluye el candado
# estricto de columnas para forzar a Word a respetar los márgenes, el centrado
# absoluto de tablas y el filtro de elegibilidad para TPI.
# NUEVO: Integración del Velocímetro Global del Equipo en la Portada (Dashboard Dual).
# NUEVO: Inyección de membretes corporativos en los ENCABEZADOS (Headers) de Word.
# NUEVO: Motor Narrativo Nivel 2 — diff_hist por disciplina, destino grupal/individual.

import matplotlib.pyplot as plt
import numpy as np
import io
import zipfile
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

def ajustar_anchos_y_centrar_tabla(tabla, anchos):
    """
    Candado de formato: Desactiva el autoajuste, centra la tabla y fuerza
    el ancho desde la raíz de la columna para evitar desbordes en los márgenes.
    """
    tabla.autofit = False
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # 1. Fijar el ancho de la columna desde la estructura principal
    for i, col in enumerate(tabla.columns):
        if i < len(anchos):
            col.width = anchos[i]
            
    # 2. Reforzar el ancho celda por celda para someter a Word
    for row in tabla.rows:
        for idx, width in enumerate(anchos):
            if idx < len(row.cells):
                row.cells[idx].width = width

def generar_velocimetro_tpi(porcentaje):
    """
    Dibuja un gráfico de velocímetro (Gauge Chart) semicircular para el TPI.
    """
    fig, ax = plt.subplots(figsize=(4, 2), subplot_kw={'projection': 'polar'})
    
    colors = ['#FF4C4C', '#FFD700', '#4CAF50']
    theta = np.linspace(0, np.pi, 100)
    
    ax.fill_between(np.linspace(np.pi, np.pi - (0.7 * np.pi), 50), 0.6, 1, color=colors[0], alpha=0.6)
    ax.fill_between(np.linspace(np.pi - (0.7 * np.pi), np.pi - (0.9 * np.pi), 50), 0.6, 1, color=colors[1], alpha=0.6)
    ax.fill_between(np.linspace(np.pi - (0.9 * np.pi), 0, 50), 0.6, 1, color=colors[2], alpha=0.6)
    
    p_grafico = min(porcentaje, 115)
    angulo_aguja = np.pi * (1 - (p_grafico / 115))
    
    ax.plot([angulo_aguja, angulo_aguja], [0, 0.9], color='black', linewidth=3, solid_capstyle='round')
    ax.plot(angulo_aguja, 0.9, marker='^', color='black', markersize=8)
    ax.plot(0, 0, marker='o', color='black', markersize=10)
    
    ax.set_ylim(0, 1)
    ax.set_yticks([])
    ax.set_xticks(np.pi * np.array([1, 0.39, 0.21, 0]))
    ax.set_xticklabels(['0%', '70%', '90%', '115%'], fontsize=10, weight='bold')
    ax.spines['polar'].set_visible(False)
    
    plt.text(0.5, 0.1, f"{porcentaje:.1f}%", transform=ax.transAxes, fontsize=20, weight='bold', ha='center', va='center')
             
    buf = io.BytesIO()
    plt.savefig(buf, format='png', transparent=True, bbox_inches='tight', dpi=150)
    plt.close(fig)
    buf.seek(0)
    return buf

def generar_grafico_distribucion(mins_natacion, mins_ciclismo, mins_trote):
    """
    Dibuja un gráfico de anillo para mostrar la distribución de disciplinas.
    Con textos en NEGRO y ajustados para legibilidad total en el Word.
    """
    fig, ax = plt.subplots(figsize=(4, 4))
    
    sizes = [mins_natacion, mins_ciclismo, mins_trote]
    labels = ['Natación', 'Ciclismo', 'Trote']
    colors = ['#1f77b4', '#ff7f0e', '#2ca02c']
    
    if sum(sizes) == 0:
        sizes = [1, 1, 1]
        labels = ['Sin Datos', 'Sin Datos', 'Sin Datos']
        
    wedges, texts, autotexts = ax.pie(
        sizes, 
        labels=labels, 
        autopct='%1.1f%%', 
        startangle=90, 
        colors=colors, 
        wedgeprops=dict(width=0.4, edgecolor='w'), 
        pctdistance=0.75,
        textprops={'color': 'black', 'weight': 'bold', 'size': 11}
    )
    
    buf = io.BytesIO()
    plt.savefig(buf, format='png', transparent=True, bbox_inches='tight', dpi=150)
    plt.close(fig)
    buf.seek(0)
    return buf

def totales_semana_anterior(dict_maestro_original, etiqueta_semana):
    """
    Totales del club en la semana inmediatamente anterior a la reportada,
    leídos del Maestro original: minutos por disciplina y triatletas completos.
    Devuelve None si no hay una semana anterior.
    """
    _, df_total = buscar_hoja(dict_maestro_original, 'TIEMPO TOTAL')
    if df_total is None:
        return None
    anteriores = [c for c in columnas_semana(df_total, excluir=etiqueta_semana)
                  if clave_orden(c) < clave_orden(etiqueta_semana)]
    if not anteriores:
        return None
    semana_prev = anteriores[-1]

    minutos = {}
    por_atleta = {}
    for disciplina in ('NATACION', 'BICICLETA', 'TROTE'):
        _, df = buscar_hoja(dict_maestro_original, disciplina)
        if df is None or semana_prev not in df.columns:
            return None
        col_id = columna_identidad(df)
        valores = df[semana_prev].apply(to_mins)
        minutos[disciplina] = int(valores.sum())
        for nombre, valor in zip(df[col_id], valores):
            llave = clean_string(nombre)
            if llave in LLAVES_BASURA:
                continue
            por_atleta.setdefault(llave, {})[disciplina] = max(valor, por_atleta.get(llave, {}).get(disciplina, 0))
    completos = sum(1 for d in por_atleta.values() if all(d.get(x, 0) > 0 for x in ('NATACION', 'BICICLETA', 'TROTE')))
    return {
        'semana': semana_prev,
        'N': minutos['NATACION'], 'B': minutos['BICICLETA'], 'R': minutos['TROTE'],
        'T': minutos['NATACION'] + minutos['BICICLETA'] + minutos['TROTE'],
        'completos': completos,
    }


def generar_insights_semana(df_semana, dict_maestro_original, etiqueta_semana, fn_media_historica):
    """
    Arma los "Insights Estratégicos" del reporte grupal con los datos reales
    de la semana. Cada insight usa un banco de frases con memoria, para que
    el texto no se repita semana a semana. Devuelve [(titulo, texto), ...].
    """
    def frase(clave, **valores):
        titulo, pool = FRASES_INSIGHTS[clave]
        texto = obtener_frase_base(clave, pool, atleta=None)
        for nombre, valor in valores.items():
            texto = texto.replace('{' + nombre + '}', str(valor))
        return titulo, texto

    def pct(parte, total):
        return f"{(100.0 * parte / total):.0f}%" if total else "0%"

    def variacion(actual, anterior):
        return (actual - anterior) / anterior if anterior else None

    insights = []
    df_activos = df_semana[df_semana['T_Mins_Real'] > 0]
    if df_activos.empty:
        return [("Semana sin registros", "No hubo actividad registrada en el club esta semana.")]

    mins_n = int(df_activos['N_Mins_Real'].sum())
    mins_b = int(df_activos['B_Mins_Real'].sum())
    mins_r = int(df_activos['R_Mins_Real'].sum())
    mins_t = mins_n + mins_b + mins_r
    pcts = {'pct_n': pct(mins_n, mins_t), 'pct_b': pct(mins_b, mins_t), 'pct_r': pct(mins_r, mins_t)}

    # 1. Distribución por disciplina
    if mins_t and mins_b / mins_t >= 0.55:
        insights.append(frase('insight_bici_dominante', **pcts))
    else:
        insights.append(frase('insight_distribucion', **pcts))

    # 2. Volumen del club vs semana anterior
    previa = totales_semana_anterior(dict_maestro_original, etiqueta_semana)
    horas_txt = to_hhmm_display(mins_t)
    if previa is not None and previa['T'] > 0:
        var_total = variacion(mins_t, previa['T'])
        if var_total > 0.10:
            insights.append(frase('insight_volumen_sube', horas=horas_txt, var_pct=f"{var_total * 100:.0f}%"))
        elif var_total < -0.10:
            insights.append(frase('insight_volumen_baja', horas=horas_txt, var_pct=f"{abs(var_total) * 100:.0f}%"))
        else:
            insights.append(frase('insight_volumen_estable', horas=horas_txt))

        # 3. Disciplina con mayor alza
        nombres_disc = {'N': 'La natación', 'B': 'El ciclismo', 'R': 'El trote'}
        actuales = {'N': mins_n, 'B': mins_b, 'R': mins_r}
        alzas = {k: variacion(actuales[k], previa[k]) for k in actuales if previa[k] > 0}
        if alzas:
            mejor = max(alzas, key=alzas.get)
            if alzas[mejor] > 0.10:
                insights.append(frase('insight_disciplina_alza', disciplina=nombres_disc[mejor],
                                      var_pct=f"{alzas[mejor] * 100:.0f}%"))

    # 4. Líder del top 3 sin alguna disciplina, o deuda de natación
    top3 = df_activos.sort_values('T_Mins_Real', ascending=False).head(3)
    lider_incompleto = None
    for _, fila in top3.iterrows():
        _, faltantes = clasificar_contexto_disciplinas(fila['N_Mins_Real'], fila['B_Mins_Real'], fila['R_Mins_Real'])
        if faltantes:
            lider_incompleto = (fila['Deportista'], ' y '.join(faltantes))
            break
    if lider_incompleto:
        insights.append(frase('insight_lider_incompleto', atleta=lider_incompleto[0], faltantes=lider_incompleto[1]))
    else:
        sin_natacion = int((df_activos['N_Mins_Real'] == 0).sum())
        if sin_natacion > 0:
            insights.append(frase('insight_sin_natacion', n=sin_natacion))

    # 5. Mayor salto personal respecto a la propia media histórica
    mejor_salto = None
    for _, fila in df_activos.iterrows():
        media = fn_media_historica(fila['MatchKey'], 'TIEMPO TOTAL')
        if media is None:
            continue
        salto = fila['T_Mins_Real'] - media
        if salto > 0 and (mejor_salto is None or salto > mejor_salto[1]):
            mejor_salto = (fila['Deportista'], salto)
    if mejor_salto is not None and mejor_salto[1] >= 60:
        insights.append(frase('insight_salto_personal', atleta=mejor_salto[0], diff=to_hhmm_display(mejor_salto[1])))

    # 6. Triatletas completos vs semana anterior
    n_completos = int(df_activos['Es_Completo'].sum())
    if previa is not None:
        insights.append(frase('insight_completos', n=n_completos, n_prev=previa['completos']))

    return insights


def generar_entregables_separados(df_semanal_procesado, dict_maestro_actualizado, info_semana, dict_maestro_original):
    """
    Genera los tres entregables (Excel Maestro, Word grupal y ZIP de fichas).

    - dict_maestro_actualizado: Maestro con la semana ya incorporada (se usa
      para récords y rachas).
    - dict_maestro_original: Maestro tal como estaba ANTES de esta semana.
      Las medias históricas se calculan desde aquí, sin la semana que se está
      reportando y solo con las semanas en que el atleta entrenó.
    """
    etiqueta_semana = info_semana['etiqueta']
    dict_maestro_actualizado = dict(dict_maestro_actualizado)

    # Memoria de frases: no repetir lo que cada atleta recibió las últimas semanas.
    _, df_memoria_anterior = buscar_hoja(dict_maestro_original, HOJA_MEMORIA_FRASES)
    reiniciar_historial_frases(df_memoria_anterior, etiqueta_semana)

    # =========================================================================
    # FASE 2: PRE-CÁLCULOS MATEMÁTICOS PARA ANÁLISIS COMPARATIVO
    # =========================================================================
    # Promedios del equipo: solo atletas con actividad esta semana.
    df_activos_semana = df_semanal_procesado[df_semanal_procesado['T_Mins_Real'] > 0]
    if df_activos_semana.empty:
        df_activos_semana = df_semanal_procesado
    promedio_equipo = {
        'Total': df_activos_semana['T_Mins_Real'].mean(),
        'Natacion': df_activos_semana['N_Mins_Real'].mean(),
        'Ciclismo': df_activos_semana['B_Mins_Real'].mean(),
        'Trote': df_activos_semana['R_Mins_Real'].mean()
    }

    # Promedios de equipo para las métricas nuevas (modo automático): solo
    # entre quienes registraron el dato.
    for clave_equipo, columna_equipo in [
        ('VelPromCiclismo', 'B_Vel_Prom_Kmh'), ('DesnivelCiclismo', 'B_Desnivel_M'),
        ('VelPromTrote', 'R_Vel_Prom_Kmh'), ('DesnivelTrote', 'R_Desnivel_M'),
    ]:
        if columna_equipo in df_semanal_procesado.columns:
            serie = pd.to_numeric(df_semanal_procesado[columna_equipo], errors='coerce')
            promedio_equipo[clave_equipo] = serie[serie > 0].mean()

    def valores_historicos(deportista_matchkey, hoja_maestro, convertir):
        """
        Valores de las semanas ANTERIORES del atleta en una hoja del Maestro
        original (sin la semana que se reporta ni las posteriores). Si el
        atleta tiene filas duplicadas, se toma el mayor valor de cada semana.
        """
        _, df_hoja = buscar_hoja(dict_maestro_original, hoja_maestro)
        if df_hoja is None or df_hoja.empty:
            return []
        col_id = columna_identidad(df_hoja)
        filas = df_hoja[df_hoja[col_id].apply(clean_string) == deportista_matchkey]
        if filas.empty:
            return []
        valores = []
        for col in columnas_semana(df_hoja, excluir=etiqueta_semana):
            if clave_orden(col) >= clave_orden(etiqueta_semana):
                continue  # solo semanas anteriores a la que se reporta
            valores.append(max(convertir(v) for v in filas[col]))
        return valores

    def a_numero(valor):
        numero = pd.to_numeric(valor, errors='coerce')
        return 0.0 if pd.isna(numero) else float(numero)

    def obtener_media_historica(deportista_matchkey, hoja_maestro):
        """Media de minutos en las semanas anteriores con actividad. None si no hay ninguna."""
        activos = [v for v in valores_historicos(deportista_matchkey, hoja_maestro, to_mins) if v > 0]
        return (sum(activos) / len(activos)) if activos else None

    def obtener_media_historica_numerica(deportista_matchkey, hoja_maestro):
        """Igual que obtener_media_historica, pero para km, km/h o metros."""
        activos = [v for v in valores_historicos(deportista_matchkey, hoja_maestro, a_numero) if v > 0]
        return (sum(activos) / len(activos)) if activos else None

    def texto_vs_historia(diff_hist, formatear_fn):
        if diff_hist is None:
            return "Vs Tu Media Histórica: es tu primera semana con registro, aún no hay con qué comparar."
        txt_hist = "MÁS" if diff_hist >= 0 else "MENOS"
        return f"Vs Tu Media Histórica: {formatear_fn(abs(diff_hist))} {txt_hist}."

    def redactar_comparacion_numerica(valor_real, valor_equipo, valor_historico, formatear_fn):
        diff_equipo = valor_real - (valor_equipo if pd.notna(valor_equipo) else 0)
        txt_equipo = "MÁS" if diff_equipo >= 0 else "MENOS"
        diff_hist = None if valor_historico is None else valor_real - valor_historico
        return (f"Rendiste {formatear_fn(abs(diff_equipo))} {txt_equipo} que el promedio del equipo. "
                f"{texto_vs_historia(diff_hist, formatear_fn)}")

    def calcular_racha_completo(matchkey):
        """Cuenta cuántas semanas consecutivas (incluida esta) el atleta fue
        Triatleta Completo, revisando el historial de las 3 hojas de tiempo."""
        def obtener_serie_semanas(hoja_nombre):
            _, df_hoja = buscar_hoja(dict_maestro_actualizado, hoja_nombre)
            if df_hoja is None or df_hoja.empty:
                return {}
            col_identidad = columna_identidad(df_hoja)
            fila = df_hoja[df_hoja[col_identidad].apply(clean_string) == matchkey]
            if fila.empty:
                return {}
            fila = fila.iloc[0]
            return {c: to_mins(fila[c]) for c in columnas_semana(df_hoja)}

        semanas_nat = obtener_serie_semanas('NATACION')
        semanas_bici = obtener_serie_semanas('BICICLETA')
        semanas_trote = obtener_serie_semanas('TROTE')

        columnas_comunes = set(semanas_nat) & set(semanas_bici) & set(semanas_trote)
        racha = 0
        columnas_hasta_hoy = [c for c in columnas_comunes if clave_orden(c) <= clave_orden(etiqueta_semana)]
        for col in sorted(columnas_hasta_hoy, key=clave_orden, reverse=True):
            if semanas_nat.get(col, 0) > 0 and semanas_bici.get(col, 0) > 0 and semanas_trote.get(col, 0) > 0:
                racha += 1
            else:
                break
        return racha

    def redactar_comparacion(minutos_reales, minutos_equipo, minutos_historicos):
        diff_equipo = minutos_reales - minutos_equipo
        txt_equipo = "MÁS" if diff_equipo >= 0 else "MENOS"
        val_equipo = to_hhmm_display(abs(diff_equipo))
        diff_hist = None if minutos_historicos is None else minutos_reales - minutos_historicos
        return (f"Rendiste {val_equipo} {txt_equipo} que el promedio del equipo. "
                f"{texto_vs_historia(diff_hist, to_hhmm_display)}")

    def calcular_diff_hist(fila, matchkey, hoja_maestro, col_real):
        """
        Diferencia en minutos entre esta semana y la media histórica del
        atleta en la disciplina. None si es su primera semana con registro.
        """
        promedio_mins = obtener_media_historica(matchkey, hoja_maestro)
        if promedio_mins is None:
            return None
        return fila[col_real] - promedio_mins

    # -------------------------------------------------------------------------
    # NUEVO (Fase 3b): RÉCORDS DEL CLUB Y SECCIONES DE MÉTRICAS NUEVAS
    # -------------------------------------------------------------------------
    def obtener_record_info(nombre_metrica):
        """Busca el récord histórico de una métrica en la hoja Records_Club del Maestro."""
        hoja_records = None
        for key_real in dict_maestro_actualizado.keys():
            if clean_string(key_real) == clean_string('Records_Club'):
                hoja_records = dict_maestro_actualizado[key_real]
                break
        if hoja_records is None or hoja_records.empty:
            return None

        fila = hoja_records[hoja_records['Métrica'] == nombre_metrica]
        if fila.empty:
            return None
        fila = fila.iloc[0]

        return {
            'valor_mostrado': fila['Récord'],
            'deportista': fila['Deportista'],
            'fecha': fila.get('Fecha'),
            # Comparación exacta contra la semana que se está reportando ahora
            # (no contra el mes calendario): evita que un récord logrado en
            # una semana anterior del mismo mes reaparezca como "nuevo".
            'es_nuevo': fila.get('Semana_Record') == etiqueta_semana,
        }

    def agregar_nota_record(nombre_metrica):
        info = obtener_record_info(nombre_metrica)
        if info is None:
            return
        p_record = doc_grupal.add_paragraph()
        if info['es_nuevo']:
            run_record = p_record.add_run(
                f"🏆 ¡NUEVO RÉCORD DEL CLUB! {info['deportista']} — {info['valor_mostrado']} ({info['fecha']})"
            )
            run_record.bold = True
            run_record.font.color.rgb = RGBColor(192, 0, 0)
        else:
            run_record = p_record.add_run(
                f"🏆 Récord histórico del club: {info['deportista']} — {info['valor_mostrado']} (logrado el {info['fecha']})"
            )
            run_record.bold = True
            run_record.italic = True
            run_record.font.color.rgb = RGBColor(184, 134, 11)
        doc_grupal.add_paragraph("")

    def fmt_km(valor):
        return f"{valor:.1f} km".replace('.', ',')

    def fmt_kmh(valor):
        return f"{valor:.1f} km/h".replace('.', ',')

    def fmt_m(valor):
        return f"{round(valor)} m"

    def agregar_seccion_metrica_nueva(titulo, columna_valor, formatear_valor_fn, unidad_header, clave_frase, nombre_metrica_record):
        """
        Agrega una sección TOP 10 completa (tabla + comentarios + récord) para
        una métrica nueva (distancia, velocidad, desnivel). Si esta semana no
        trae el dato (modo Excel manual), no agrega nada.
        """
        if columna_valor not in df_semanal_procesado.columns:
            return

        doc_grupal.add_heading(titulo, level=2)

        tabla_metrica = doc_grupal.add_table(rows=1, cols=3)
        tabla_metrica.style = 'Light Grid Accent 1'
        ajustar_anchos_y_centrar_tabla(tabla_metrica, [Inches(0.5), Inches(3.5), Inches(1.5)])

        c_m = tabla_metrica.rows[0].cells
        c_m[0].text = 'Pos.'
        c_m[1].text = 'Deportista'
        c_m[2].text = unidad_header

        df_top_metrica = df_semanal_procesado[df_semanal_procesado[columna_valor] > 0].sort_values(by=columna_valor, ascending=False).head(10)

        for pos, (_, fila) in enumerate(df_top_metrica.iterrows(), 1):
            rc = tabla_metrica.add_row().cells
            rc[0].text = str(pos)
            rc[1].text = str(fila['Deportista'])
            rc[2].text = formatear_valor_fn(fila[columna_valor])

        doc_grupal.add_paragraph("")

        for pos, (_, fila) in enumerate(df_top_metrica.head(3).iterrows(), 1):
            valor_txt = formatear_valor_fn(fila[columna_valor])
            atleta_fila = str(fila['Deportista'])
            frase = obtener_frase_base(clave_frase, FRASES.get(clave_frase, []), atleta=atleta_fila)
            frase = frase.replace('{atleta}', atleta_fila).replace('{valor}', valor_txt)
            doc_grupal.add_paragraph(f"{medallas.get(pos, '')} {frase}")

        doc_grupal.add_paragraph("")
        agregar_nota_record(nombre_metrica_record)

    # =========================================================================
    # 6.1: EL EXCEL MAESTRO SE ESCRIBE AL FINAL (sección 6.4), para incluir
    # la memoria de frases que usaron el Word y las fichas.
    # =========================================================================

    # =========================================================================
    # 6.2: GENERACIÓN DEL REPORTE GRUPAL DEL CLUB (WORD AVANZADO)
    # =========================================================================
    doc_grupal = Document()
    
    # FORZAR CALIBRI EN TODO EL DOCUMENTO GRUPAL
    style_normal = doc_grupal.styles['Normal']
    font_normal = style_normal.font
    font_normal.name = 'Calibri'
    font_normal.size = Pt(11)

    # --- NUEVO: MEMBRETE EN EL ENCABEZADO (HEADER) - REPORTE GRUPAL ---
    try:
        header_grupal = doc_grupal.sections[0].header
        p_head_g = header_grupal.paragraphs[0]
        p_head_g.alignment = WD_ALIGN_PARAGRAPH.RIGHT # Alineado a la esquina derecha
        p_head_g.add_run().add_picture("Tym Logo.jpg", width=Inches(0.8)) # Tamaño corporativo (0.8)
    except Exception:
        pass 
    # ------------------------------------------------------------------

    num_semana = str(etiqueta_semana).replace('Sem ', '')
    medallas = {1: "🥇", 2: "🥈", 3: "🥉"}
    
    # --- PÁGINA 1: PORTADA, INTRODUCCIÓN Y DATOS GENERALES ---
    doc_grupal.add_heading(f"Reporte Semanal Club Tym Triatlón \nSemana {num_semana}", 0)
    p_rango = doc_grupal.add_paragraph()
    p_rango.add_run(f"Semana del {semanas.texto_rango(info_semana)}").italic = True
    doc_grupal.add_paragraph("") 
    
    doc_grupal.add_heading("1. Introducción General", level=1)
    p_intro = doc_grupal.add_paragraph()
    run_intro = p_intro.add_run("[ESPACIO PARA EDICIÓN MANUAL: Inserta aquí tu introducción de 4 líneas]")
    run_intro.bold = True
    run_intro.font.color.rgb = RGBColor(255, 0, 0)
    doc_grupal.add_paragraph("") 
    
    doc_grupal.add_heading("2. Datos Generales de la Semana", level=1)
    df_activos = df_semanal_procesado[df_semanal_procesado['T_Mins_Real'] > 0]
    mins_n = df_activos['N_Mins_Real'].sum()
    mins_b = df_activos['B_Mins_Real'].sum()
    mins_r = df_activos['R_Mins_Real'].sum()
    mins_totales = df_activos['T_Mins_Real'].sum()
    
    # Cálculo del nuevo KPI Global del Equipo
    tpi_promedio_equipo = df_activos['TPI_Global'].mean() if not df_activos.empty else 0.0
    
    p_res = doc_grupal.add_paragraph()
    p_res.add_run(f"Atletas activos esta semana: {len(df_activos)}\n").bold = True
    p_res.add_run(f"Horas de entrenamiento total del Equipo: {to_hhmm_display(mins_totales)}\n").bold = True
    p_res.add_run(f"Cumplimiento Promedio del Equipo (TPI): {tpi_promedio_equipo:.1f}%\n\n").bold = True
    p_res.add_run(f"Distribución por disciplina:\n")
    p_res.add_run(f"• Natación: {to_hhmm_display(mins_n)}\n")
    p_res.add_run(f"• Ciclismo: {to_hhmm_display(mins_b)}\n")
    p_res.add_run(f"• Trote: {to_hhmm_display(mins_r)}")
    doc_grupal.add_paragraph("") 
    
    # Dashboard Dual: Tabla invisible para gráficos lado a lado
    doc_grupal.add_heading("Visión Gráfica del Equipo", level=2)
    
    tabla_graficos = doc_grupal.add_table(rows=1, cols=2)
    # Ancho total = 5.6 pulgadas (Encaja perfecto en los márgenes de Word)
    ajustar_anchos_y_centrar_tabla(tabla_graficos, [Inches(2.8), Inches(2.8)])
    
    celda_anillo = tabla_graficos.rows[0].cells[0]
    celda_tpi = tabla_graficos.rows[0].cells[1]
    
    # Gráfico 1: Anillo de Disciplinas (Izquierda)
    img_dist = generar_grafico_distribucion(mins_n, mins_b, mins_r)
    p_anillo = celda_anillo.paragraphs[0]
    p_anillo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_anillo.add_run("Distribución de Horas\n").bold = True
    p_anillo.add_run().add_picture(img_dist, width=Inches(2.7))
    
    # Gráfico 2: Velocímetro Global (Derecha)
    img_tpi_global = generar_velocimetro_tpi(tpi_promedio_equipo)
    p_tpi = celda_tpi.paragraphs[0]
    p_tpi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tpi.add_run("Adherencia al Plan (TPI)\n").bold = True
    p_tpi.add_run().add_picture(img_tpi_global, width=Inches(2.7))
    
    doc_grupal.add_page_break() 

    # --- PÁGINA 2: TOP 10 TRIATLETAS COMPLETOS (comentarios solo al top 5) ---
    TOPE_LISTA_COMPLETOS = 10
    TOPE_COMENTARIOS_COMPLETOS = 5
    df_completos = df_semanal_procesado[df_semanal_procesado['Es_Completo'] == True]
    n_completos_total = len(df_completos)
    df_top_completos = df_completos.sort_values(by='T_Mins_Real', ascending=False).head(TOPE_LISTA_COMPLETOS)

    doc_grupal.add_heading("3. TOP 10 TRIATLETAS COMPLETOS", level=1)
    doc_grupal.add_paragraph("(Entrenamiento registrado en las 3 disciplinas)")
    if n_completos_total > TOPE_LISTA_COMPLETOS:
        doc_grupal.add_paragraph(
            f"Esta semana {n_completos_total} atletas registraron las 3 disciplinas; "
            f"aquí van los {TOPE_LISTA_COMPLETOS} con más tiempo total.")
    
    tabla_completos = doc_grupal.add_table(rows=1, cols=6)
    tabla_completos.style = 'Light Grid Accent 1'
    
    # Ancho total = 5.8 pulgadas (Garantiza no salirse de la hoja)
    ajustar_anchos_y_centrar_tabla(tabla_completos, [Inches(0.4), Inches(2.2), Inches(0.8), Inches(0.8), Inches(0.8), Inches(0.8)])
    
    cc = tabla_completos.rows[0].cells
    cc[0].text = '#'
    cc[1].text = 'Deportista'
    cc[2].text = 'Total'
    cc[3].text = 'Nat.'
    cc[4].text = 'Bici'
    cc[5].text = 'Trote'
    
    for pos, (_, fila) in enumerate(df_top_completos.iterrows(), 1):
        rc = tabla_completos.add_row().cells
        rc[0].text = str(pos)
        rc[1].text = str(fila['Deportista'])
        rc[2].text = to_hhmm_display(fila['T_Mins_Real'])
        rc[3].text = to_hhmm_display(fila['N_Mins_Real'])
        rc[4].text = to_hhmm_display(fila['B_Mins_Real'])
        rc[5].text = to_hhmm_display(fila['R_Mins_Real'])
        
    doc_grupal.add_paragraph("") 
        
    doc_grupal.add_heading("Comentarios del Grupo de Élite (Completos):", level=2)
    # PUNTO 3: diff_hist del tiempo total, destino grupal
    for pos, (_, fila) in enumerate(df_top_completos.head(TOPE_COMENTARIOS_COMPLETOS).iterrows(), 1):
        mk = fila['MatchKey']
        diff = calcular_diff_hist(fila, mk, 'TIEMPO TOTAL', 'T_Mins_Real')
        comentario = generar_comentario(fila, 'Completos', pos,
                                        diff_hist_mins=diff, destino='grupal')
        icono = "🏆" if pos == 1 else "🏅"
        doc_grupal.add_paragraph(f"{icono} {comentario}")
        
    doc_grupal.add_page_break() 

    # --- PÁGINA 3: TOP 10 ADHERENCIA AL PLAN ---
    doc_grupal.add_heading("📈 4. TOP 10 ADHERENCIA AL PLAN (TPI GLOBAL)", level=1)
    doc_grupal.add_paragraph("")

    # Filtro estricto para Adherencia
    def es_elegible_para_podio_tpi(row):
        if row.get('Natacion_Plan_Hrs', 0) > 0 and row.get('N_Mins_Real', 0) == 0: return False
        if row.get('Ciclismo_Plan_Hrs', 0) > 0 and row.get('B_Mins_Real', 0) == 0: return False
        if row.get('Trote_Plan_Hrs', 0) > 0 and row.get('R_Mins_Real', 0) == 0: return False
        if row.get('T_Mins_Real', 0) == 0: return False
        return True

    df_elegibles_tpi = df_semanal_procesado[df_semanal_procesado.apply(es_elegible_para_podio_tpi, axis=1)]
    # Desempate: con TPI igual (ej. varios en el tope de 115%), primero quien entrenó más tiempo.
    df_ranking_tpi = df_elegibles_tpi.sort_values(by=['TPI_Global', 'T_Mins_Real'], ascending=[False, False]).head(10)

    tabla_tpi = doc_grupal.add_table(rows=1, cols=3)
    tabla_tpi.style = 'Light Grid Accent 1'
    ajustar_anchos_y_centrar_tabla(tabla_tpi, [Inches(0.5), Inches(3.5), Inches(1.5)])

    c_tpi = tabla_tpi.rows[0].cells
    c_tpi[0].text = 'Pos.'
    c_tpi[1].text = 'Deportista'
    c_tpi[2].text = 'TPI Global %'

    for pos, (_, fila) in enumerate(df_ranking_tpi.iterrows(), 1):
        rc = tabla_tpi.add_row().cells
        rc[0].text = str(pos)
        rc[1].text = str(fila['Deportista'])
        rc[2].text = f"{fila['TPI_Global']:.1f}%"

    doc_grupal.add_paragraph("")

    doc_grupal.add_heading("Comentarios del Podio (Adherencia):", level=2)
    # PUNTO 4: diff_hist del tiempo total, destino grupal
    for pos, (_, fila) in enumerate(df_ranking_tpi.head(3).iterrows(), 1):
        mk = fila['MatchKey']
        diff = calcular_diff_hist(fila, mk, 'TIEMPO TOTAL', 'T_Mins_Real')
        comentario = generar_comentario(fila, 'TPI', pos,
                                        diff_hist_mins=diff, destino='grupal')
        doc_grupal.add_paragraph(f"{medallas.get(pos, '')} {comentario}")

    doc_grupal.add_paragraph("")
    # El TPI tiene tope de 115%: en vez de un "récord", se informa cuántos llegaron al tope.
    n_tope_tpi = int((df_semanal_procesado['TPI_Global'] >= 115 - 1e-9).sum())
    if n_tope_tpi > 0:
        p_tope = doc_grupal.add_paragraph()
        texto_tope = (f"🏆 {n_tope_tpi} atleta{'s' if n_tope_tpi != 1 else ''} alcanz"
                      f"{'aron' if n_tope_tpi != 1 else 'ó'} el máximo de adherencia (115%) esta semana.")
        run_tope = p_tope.add_run(texto_tope)
        run_tope.bold = True
        run_tope.font.color.rgb = RGBColor(184, 134, 11)
        doc_grupal.add_paragraph("")
    doc_grupal.add_page_break()

    # --- PÁGINA 4: TOP 10 TIEMPO TOTAL (independiente, no pertenece a una disciplina) ---
    doc_grupal.add_heading("⏱️ 5. TOP 10 TIEMPO TOTAL", level=1)
    doc_grupal.add_paragraph("")

    tabla_tiempo_total = doc_grupal.add_table(rows=1, cols=3)
    tabla_tiempo_total.style = 'Light Grid Accent 1'
    ajustar_anchos_y_centrar_tabla(tabla_tiempo_total, [Inches(0.5), Inches(3.5), Inches(1.5)])
    ct = tabla_tiempo_total.rows[0].cells
    ct[0].text = 'Pos.'
    ct[1].text = 'Deportista'
    ct[2].text = 'Tiempo'

    df_tiempo_total = df_semanal_procesado[df_semanal_procesado['T_Mins_Real'] > 0].sort_values(by='T_Mins_Real', ascending=False).head(10)
    for pos, (_, fila) in enumerate(df_tiempo_total.iterrows(), 1):
        rc = tabla_tiempo_total.add_row().cells
        rc[0].text = str(pos)
        rc[1].text = str(fila['Deportista'])
        rc[2].text = to_hhmm_display(fila['T_Mins_Real'])

    doc_grupal.add_paragraph("")
    doc_grupal.add_heading("Comentarios del Podio (General):", level=2)
    for pos, (_, fila) in enumerate(df_tiempo_total.head(3).iterrows(), 1):
        mk = fila['MatchKey']
        diff = calcular_diff_hist(fila, mk, 'TIEMPO TOTAL', 'T_Mins_Real')
        comentario = generar_comentario(fila, 'General', pos,
                                        diff_hist_mins=diff, destino='grupal')
        doc_grupal.add_paragraph(f"{medallas.get(pos, '')} {comentario}")

    doc_grupal.add_paragraph("")
    agregar_nota_record('Tiempo Total')
    doc_grupal.add_page_break()

    # --- PÁGINAS 5 a 7: MÉTRICAS AGRUPADAS POR DISCIPLINA ---
    # Cada grupo: Tiempo Acumulado (motor narrativo de siempre) + métricas
    # nuevas (distancia, salida más larga, velocidad, desnivel donde aplica).
    def agregar_bloque_tiempo_disciplina(titulo, columna, categoria_frase, hoja_hist, nombre_metrica_record):
        doc_grupal.add_heading(titulo, level=2)
        doc_grupal.add_paragraph("")

        tabla_disc = doc_grupal.add_table(rows=1, cols=3)
        tabla_disc.style = 'Light Grid Accent 1'
        ajustar_anchos_y_centrar_tabla(tabla_disc, [Inches(0.5), Inches(3.5), Inches(1.5)])

        cd = tabla_disc.rows[0].cells
        cd[0].text = 'Pos.'
        cd[1].text = 'Deportista'
        cd[2].text = 'Tiempo'

        df_disc = df_semanal_procesado[df_semanal_procesado[columna] > 0].sort_values(by=columna, ascending=False).head(10)
        for pos, (_, fila) in enumerate(df_disc.iterrows(), 1):
            rc = tabla_disc.add_row().cells
            rc[0].text = str(pos)
            rc[1].text = str(fila['Deportista'])
            rc[2].text = to_hhmm_display(fila[columna])

        doc_grupal.add_paragraph("")

        for pos, (_, fila) in enumerate(df_disc.head(3).iterrows(), 1):
            mk = fila['MatchKey']
            diff = calcular_diff_hist(fila, mk, hoja_hist, columna)
            comentario = generar_comentario(fila, categoria_frase, pos,
                                            diff_hist_mins=diff, destino='grupal')
            doc_grupal.add_paragraph(f"{medallas.get(pos, '')} {comentario}")

        doc_grupal.add_paragraph("")
        agregar_nota_record(nombre_metrica_record)

    # --- 6. MÉTRICAS DE NATACIÓN ---
    doc_grupal.add_heading("6. 🏊‍♂️ Métricas de Natación", level=1)
    agregar_bloque_tiempo_disciplina("Top 10 Tiempo Acumulado — Natación", 'N_Mins_Real', 'Natación', 'NATACION', 'Tiempo Natación')
    agregar_seccion_metrica_nueva("Top 10 Distancia Acumulada — Natación", 'N_Km_Real', fmt_km, 'Distancia', 'distancia_natacion_grupal', 'Distancia Natación')
    doc_grupal.add_page_break()

    # --- 7. MÉTRICAS DE CICLISMO ---
    doc_grupal.add_heading("7. 🚴‍♂️ Métricas de Ciclismo", level=1)
    agregar_bloque_tiempo_disciplina("Top 10 Tiempo Acumulado — Ciclismo", 'B_Mins_Real', 'Bicicleta', 'BICICLETA', 'Tiempo Ciclismo')
    agregar_seccion_metrica_nueva("Top 10 Distancia Acumulada — Ciclismo", 'B_Km_Real', fmt_km, 'Distancia', 'distancia_ciclismo_grupal', 'Distancia Ciclismo')
    agregar_seccion_metrica_nueva("Top 10 Salida Individual Más Larga — Ciclismo", 'B_Salida_Mas_Larga_Km', fmt_km, 'Distancia', 'salida_mas_larga_ciclismo_grupal', 'Salida Más Larga Ciclismo')
    doc_grupal.add_page_break()
    agregar_seccion_metrica_nueva("Top 10 Velocidad Promedio — Ciclismo", 'B_Vel_Prom_Kmh', fmt_kmh, 'Vel. Prom.', 'velocidad_prom_ciclismo_grupal', 'Velocidad Promedio Ciclismo')
    agregar_seccion_metrica_nueva("Top 10 Velocidad Máxima — Ciclismo", 'B_Vel_Max_Kmh', fmt_kmh, 'Vel. Máx.', 'velocidad_max_ciclismo_grupal', 'Velocidad Máxima Ciclismo')
    agregar_seccion_metrica_nueva("Top 10 Desnivel Acumulado — Ciclismo", 'B_Desnivel_M', fmt_m, 'Desnivel', 'desnivel_ciclismo_grupal', 'Desnivel Ciclismo')
    doc_grupal.add_page_break()

    # --- 8. MÉTRICAS DE TROTE ---
    doc_grupal.add_heading("8. 🏃‍♂️ Métricas de Trote", level=1)
    agregar_bloque_tiempo_disciplina("Top 10 Tiempo Acumulado — Trote", 'R_Mins_Real', 'Trote', 'TROTE', 'Tiempo Trote')
    agregar_seccion_metrica_nueva("Top 10 Distancia Acumulada — Trote", 'R_Km_Real', fmt_km, 'Distancia', 'distancia_trote_grupal', 'Distancia Trote')
    agregar_seccion_metrica_nueva("Top 10 Salida Individual Más Larga — Trote", 'R_Salida_Mas_Larga_Km', fmt_km, 'Distancia', 'salida_mas_larga_trote_grupal', 'Salida Más Larga Trote')
    doc_grupal.add_page_break()
    agregar_seccion_metrica_nueva("Top 10 Velocidad Promedio — Trote", 'R_Vel_Prom_Kmh', fmt_kmh, 'Vel. Prom.', 'velocidad_prom_trote_grupal', 'Velocidad Promedio Trote')
    agregar_seccion_metrica_nueva("Top 10 Velocidad Máxima — Trote", 'R_Vel_Max_Kmh', fmt_kmh, 'Vel. Máx.', 'velocidad_max_trote_grupal', 'Velocidad Máxima Trote')
    agregar_seccion_metrica_nueva("Top 10 Desnivel Acumulado — Trote", 'R_Desnivel_M', fmt_m, 'Desnivel', 'desnivel_trote_grupal', 'Desnivel Trote')
    doc_grupal.add_page_break()

    # --- PÁGINA 8: ESTRATEGIA Y CONCLUSIONES ---
    doc_grupal.add_heading("💡 9. Insights Estratégicos", level=1)
    doc_grupal.add_paragraph("") 
    
    for titulo_insight, texto_insight in generar_insights_semana(df_semanal_procesado, dict_maestro_original, etiqueta_semana, obtener_media_historica):
        p_ins = doc_grupal.add_paragraph()
        p_ins.add_run(f"{titulo_insight}: ").bold = True
        p_ins.add_run(texto_insight)

    doc_grupal.add_paragraph("") 
    
    doc_grupal.add_heading("10. Conclusiones Generales", level=1)
    p_cierre = doc_grupal.add_paragraph()
    run_cierre = p_cierre.add_run("[ESPACIO PARA EDICIÓN MANUAL: Inserta aquí tus conclusiones finales y el cierre de la semana]")
    run_cierre.bold = True
    run_cierre.font.color.rgb = RGBColor(255, 0, 0)

    buffer_word_grupal = io.BytesIO()
    doc_grupal.save(buffer_word_grupal)
    buffer_word_grupal.seek(0)

    # =========================================================================
    # 6.3: GENERACIÓN DE FICHAS INDIVIDUALES (ZIP) 
    # =========================================================================
    buffer_zip_fichas = io.BytesIO()
    
    with zipfile.ZipFile(buffer_zip_fichas, "a", zipfile.ZIP_DEFLATED) as archivo_zip:
        
        for index, row_atleta in df_semanal_procesado.iterrows():
            if row_atleta['T_Mins_Real'] > 0:
                doc_i = Document()
                
                style_ind = doc_i.styles['Normal']
                font_ind = style_ind.font
                font_ind.name = 'Calibri'
                font_ind.size = Pt(11)
                
                # --- NUEVO: MEMBRETE DOBLE EN EL ENCABEZADO - FICHAS INDIVIDUALES ---
                try:
                    header_i = doc_i.sections[0].header
                    # Creamos una tabla invisible en el encabezado para posicionar en los extremos
                    tabla_header = header_i.add_table(rows=1, cols=2, width=Inches(6.5))
                    
                    # Logo Metri KM a la Izquierda
                    celda_izq = tabla_header.cell(0, 0)
                    p_izq = celda_izq.paragraphs[0]
                    p_izq.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    p_izq.add_run().add_picture("logo_metrikm.png", width=Inches(0.8))
                    
                    # Logo TYM a la Derecha
                    celda_der = tabla_header.cell(0, 1)
                    p_der = celda_der.paragraphs[0]
                    p_der.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    p_der.add_run().add_picture("Tym Logo.jpg", width=Inches(0.8))
                except Exception:
                    pass
                # --------------------------------------------------------------------
                
                doc_i.add_heading(f"Análisis de Rendimiento Personal: {row_atleta['Deportista']}", 0)
                
                p_sub = doc_i.add_paragraph()
                p_sub.add_run(f"Semana de Entrenamiento: {num_semana} ({semanas.texto_rango(info_semana)})").bold = True
                doc_i.add_paragraph("") 
                
                # --- BLOQUE 1: VELOCÍMETRO DE ADHERENCIA (TPI) ---
                doc_i.add_heading("CUMPLIMIENTO DE PLAN (TPI)", level=2)
                p_tpi_intro = doc_i.add_paragraph("Tu Índice de Adherencia Global esta semana:")
                p_tpi_intro.alignment = WD_ALIGN_PARAGRAPH.CENTER
                
                img_velocimetro = generar_velocimetro_tpi(row_atleta['TPI_Global'])
                para_img = doc_i.add_paragraph()
                para_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para_img.add_run().add_picture(img_velocimetro, width=Inches(3.5))
                doc_i.add_paragraph("") 
                
                tabla_desglose = doc_i.add_table(rows=1, cols=4)
                tabla_desglose.style = 'Table Grid'
                ajustar_anchos_y_centrar_tabla(tabla_desglose, [Inches(1.5), Inches(1.2), Inches(1.2), Inches(1.2)])
                
                c_cab = tabla_desglose.rows[0].cells
                c_cab[0].text = 'Disciplina'
                c_cab[1].text = 'Real'
                c_cab[2].text = 'Meta'
                c_cab[3].text = 'TPI %'
                
                matriz = [
                    ('Natación', 'N_Mins_Real', 'Natacion_Plan_Hrs', 'TPI_Natacion'),
                    ('Ciclismo', 'B_Mins_Real', 'Ciclismo_Plan_Hrs', 'TPI_Ciclismo'),
                    ('Trote', 'R_Mins_Real', 'Trote_Plan_Hrs', 'TPI_Trote')
                ]
                
                for d, c_r, c_m, c_tpi in matriz:
                    rc = tabla_desglose.add_row().cells
                    rc[0].text = d
                    rc[1].text = to_hhmm_display(row_atleta[c_r])
                    rc[2].text = f"{row_atleta[c_m]:.1f}h"
                    
                    run_tpi = rc[3].paragraphs[0].add_run(f"{row_atleta[c_tpi]:.1f}%")
                    run_tpi.bold = True
                    
                    tpi_val = row_atleta[c_tpi]
                    if tpi_val < 70:
                        run_tpi.font.color.rgb = RGBColor(255, 0, 0)
                    elif tpi_val <= 90:
                        run_tpi.font.color.rgb = RGBColor(204, 153, 0)
                    else:
                        run_tpi.font.color.rgb = RGBColor(0, 153, 0)
                        
                doc_i.add_paragraph("")

                # --- NUEVO (Fase 3c): RACHA DE CONSTANCIA ---
                mk = row_atleta['MatchKey']
                racha = calcular_racha_completo(mk)
                if racha > 0:
                    doc_i.add_heading("🔥 Racha de Constancia", level=2)
                    p_racha = doc_i.add_paragraph()
                    plural = "s" if racha != 1 else ""
                    p_racha.add_run(
                        f"Llevas {racha} semana{plural} consecutiva{plural} como Triatleta Completo "
                        f"(entrenando las 3 disciplinas). ¡Sigue así!"
                    ).bold = True
                    doc_i.add_paragraph("")

                # --- BLOQUE 2: ANÁLISIS HISTÓRICO COMPARATIVO ---
                bloques_analisis = [
                    ('TIEMPO TOTAL', 'T_Mins_Real', 'Total', 'TIEMPO TOTAL'),
                    ('NATACIÓN', 'N_Mins_Real', 'Natacion', 'NATACION'),
                    ('CICLISMO', 'B_Mins_Real', 'Ciclismo', 'BICICLETA'),
                    ('TROTE', 'R_Mins_Real', 'Trote', 'TROTE')
                ]

                # NUEVO (Fase 3c): comparaciones extendidas de velocidad y desnivel,
                # solo Ciclismo y Trote, y solo si la semana trae esos datos.
                comparaciones_extendidas_por_bloque = {
                    'CICLISMO': [
                        ('B_Vel_Prom_Kmh', 'VelPromCiclismo', 'Velocidad_Prom_Ciclismo', 'Velocidad promedio actual', fmt_kmh),
                        ('B_Desnivel_M', 'DesnivelCiclismo', 'Desnivel_Ciclismo', 'Desnivel actual', fmt_m),
                    ],
                    'TROTE': [
                        ('R_Vel_Prom_Kmh', 'VelPromTrote', 'Velocidad_Prom_Trote', 'Velocidad promedio actual', fmt_kmh),
                        ('R_Desnivel_M', 'DesnivelTrote', 'Desnivel_Trote', 'Desnivel actual', fmt_m),
                    ],
                }

                for titulo_bloque, col_real, llave_equipo, hoja_historia in bloques_analisis:
                    doc_i.add_heading(titulo_bloque, level=2)
                    p_dato = doc_i.add_paragraph()

                    run_volumen = p_dato.add_run(f"Volumen actual: {to_hhmm_display(row_atleta[col_real])} ")
                    run_volumen.bold = True

                    hist_mins = obtener_media_historica(mk, hoja_historia)
                    texto_comp = redactar_comparacion(row_atleta[col_real], promedio_equipo[llave_equipo], hist_mins)
                    p_dato.add_run(texto_comp)

                    for col_ext, clave_equipo_ext, hoja_ext, etiqueta_ext, fmt_fn in comparaciones_extendidas_por_bloque.get(titulo_bloque, []):
                        if col_ext not in row_atleta.index or clave_equipo_ext not in promedio_equipo:
                            continue
                        if row_atleta[col_ext] <= 0:
                            continue
                        hist_valor_ext = obtener_media_historica_numerica(mk, hoja_ext)
                        texto_comp_ext = redactar_comparacion_numerica(
                            row_atleta[col_ext], promedio_equipo[clave_equipo_ext], hist_valor_ext, fmt_fn
                        )
                        p_ext = doc_i.add_paragraph()
                        p_ext.add_run(f"{etiqueta_ext}: {fmt_fn(row_atleta[col_ext])} ").bold = True
                        p_ext.add_run(texto_comp_ext)

                doc_i.add_paragraph("")

                # --- BLOQUE 3: EVALUACIÓN TÉCNICA (MOTOR NARRATIVO NIVEL 2) ---
                doc_i.add_heading("Evaluación Técnica", level=2)

                # PUNTO 6: diff_hist tiempo total para comentario general en 2ª persona
                mk = row_atleta['MatchKey']
                diff_total = calcular_diff_hist(row_atleta, mk, 'TIEMPO TOTAL', 'T_Mins_Real')
                comentario_general = generar_comentario(
                    row_atleta, 'General', 1,
                    diff_hist_mins=diff_total,
                    destino='individual'
                )
                doc_i.add_paragraph(comentario_general)

                # PUNTO 6: Comentario por cada disciplina activa con diff propio
                disc_ficha = [
                    ('Natación',  'N_Mins_Real', 'NATACION'),
                    ('Bicicleta', 'B_Mins_Real', 'BICICLETA'),
                    ('Trote',     'R_Mins_Real', 'TROTE'),
                ]
                for nombre_disc, col_disc, hoja_disc in disc_ficha:
                    if row_atleta[col_disc] > 0:
                        diff_disc = calcular_diff_hist(
                            row_atleta, mk, hoja_disc, col_disc)
                        comentario_disc = generar_comentario(
                            row_atleta, nombre_disc, 1,
                            diff_hist_mins=diff_disc,
                            destino='individual'
                        )
                        doc_i.add_paragraph(comentario_disc)

                # --- NUEVO (Fase 3c): DATOS PERSONALES (sin comparar ni rankear) ---
                def agregar_bloque_dato_personal(titulo, valor_promedio, valor_maximo, sufijo):
                    if pd.isna(valor_promedio) and pd.isna(valor_maximo):
                        return
                    doc_i.add_paragraph("")
                    doc_i.add_heading(titulo, level=2)
                    tabla_personal = doc_i.add_table(rows=1, cols=3)
                    tabla_personal.style = 'Table Grid'
                    ajustar_anchos_y_centrar_tabla(tabla_personal, [Inches(2.0), Inches(1.75), Inches(1.75)])
                    cp = tabla_personal.rows[0].cells
                    cp[0].text = 'Semana'
                    cp[1].text = 'Promedio'
                    cp[2].text = 'Máxima'
                    rp = tabla_personal.add_row().cells
                    rp[0].text = etiqueta_semana
                    rp[1].text = f"{int(valor_promedio)}{sufijo}" if pd.notna(valor_promedio) else "Sin datos"
                    rp[2].text = f"{int(valor_maximo)}{sufijo}" if pd.notna(valor_maximo) else "Sin datos"
                    p_nota = doc_i.add_paragraph()
                    run_nota = p_nota.add_run("Este dato es solo tuyo — no se compara ni se rankea contra el resto del club.")
                    run_nota.italic = True

                if 'Pulso_Promedio' in row_atleta.index:
                    agregar_bloque_dato_personal(
                        "Frecuencia Cardíaca",
                        row_atleta.get('Pulso_Promedio'), row_atleta.get('Pulso_Maximo'), " ppm"
                    )

                if 'Potencia_Promedio' in row_atleta.index:
                    agregar_bloque_dato_personal(
                        "Potencia Promedio — Ciclismo",
                        row_atleta.get('Potencia_Promedio'), row_atleta.get('Potencia_Maxima'), " W"
                    )

                doc_i.add_paragraph("\n──────────────────────────────────────────────────")
                doc_i.add_paragraph("Generado por Plataforma Metri KM - TYM")
                
                buffer_word_individual = io.BytesIO()
                doc_i.save(buffer_word_individual)
                
                nombre_archivo = f"Reporte_{clean_string(row_atleta['Deportista'])}.docx"
                archivo_zip.writestr(nombre_archivo, buffer_word_individual.getvalue())

    buffer_zip_fichas.seek(0)

    # =========================================================================
    # 6.4: EXCEL MAESTRO (incluye la memoria de frases de este reporte)
    # =========================================================================
    nombre_memoria, _ = buscar_hoja(dict_maestro_actualizado, HOJA_MEMORIA_FRASES)
    if nombre_memoria is not None:
        del dict_maestro_actualizado[nombre_memoria]
    dict_maestro_actualizado[HOJA_MEMORIA_FRASES] = construir_memoria_frases(df_memoria_anterior, etiqueta_semana)
    dict_maestro_actualizado = ordenar_pestanas(dict_maestro_actualizado)
    buffer_excel = escribir_maestro_excel(dict_maestro_actualizado)

    return {
        'excel_maestro': buffer_excel,
        'word_grupal': buffer_word_grupal,
        'zip_fichas': buffer_zip_fichas,
        'dict_maestro_final': dict_maestro_actualizado,
    }

# =============================================================================
# FIN DE SECCIÓN 6
# =============================================================================
    
# *****************************************************************************
# SECCIÓN 7: INTERFAZ DE USUARIO, ORQUESTACIÓN Y CONSOLA DE DEBUG
# *****************************************************************************

# -----------------------------------------------------------------------------
# 7.1: CONFIGURACIÓN VISUAL DEL PANEL CENTRAL Y SIDEBAR
# -----------------------------------------------------------------------------
# Configuración de la pestaña del navegador
st.set_page_config(
    page_title="Metri KM - TYM",
    page_icon="⏱️",
    layout="wide"
)

# Semana a procesar: siempre la semana vencida (no se elige).
INFO_SEMANA = semanas.semana_vencida()

# Versión visible en la barra lateral. Subir VERSION_APP en cada cambio
# relevante; el commit se lee de git (Streamlit Cloud despliega un clon).
VERSION_APP = "3.2"


@st.cache_resource
def version_en_ejecucion():
    import subprocess
    try:
        salida = subprocess.run(
            ["git", "log", "-1", "--format=%h|%cd", "--date=format:%d-%m-%Y"],
            capture_output=True, text=True, timeout=5,
            cwd=os.path.dirname(os.path.abspath(__file__)))
        if salida.returncode == 0 and "|" in salida.stdout:
            commit, fecha = salida.stdout.strip().split("|", 1)
            return f"v{VERSION_APP} · {fecha} · {commit}"
    except Exception:
        pass
    return f"v{VERSION_APP}"

# --- Cabecera Principal (Logos y Título) ---
col_izq, col_centro, col_der = st.columns([1, 6, 1])

with col_izq:
    try:
        st.image("logo_metrikm.png", width="stretch")
    except:
        st.info("🖼️ Metri KM")

with col_centro:
    st.title("Metri KM - TYM")
    st.markdown("### Plataforma de Inteligencia Deportiva y Adherencia al Plan")

with col_der:
    try:
        st.image("Tym Logo.jpg", width="stretch")
    except:
        st.info("🖼️ TYM")

# --- Panel Lateral (Sidebar) ---
with st.sidebar:
    # Logo superior en el menú de controles
    try:
        st.image("logo_metrikm.png", width="stretch")
    except:
        pass
        
    st.caption(f"🔖 Versión de la app: {version_en_ejecucion()}")
    st.header("📅 Semana a procesar")
    st.markdown(f"**{INFO_SEMANA['etiqueta']}**  \n{semanas.texto_rango(INFO_SEMANA)}")
    st.caption("Siempre se procesa la semana vencida (lunes a domingo de la semana pasada). "
               "Si esa semana ya está en el Maestro, se reemplaza por una versión nueva.")

    st.divider()
    st.header("⚙️ 1. Entradas de Sistema")
    st.markdown("Carga los archivos obligatorios para iniciar el procesamiento.")

    st.markdown("**A. Maestro Histórico**")
    st.caption("Se lee automáticamente desde Google Drive. Se guarda en Drive solo cuando aprietas "
               "\"💾 Guardar Maestro en Drive\", después de revisar los entregables.")

    st.markdown("**B. Datos de Entrenamiento (Strava)**")
    fuente_datos_strava = st.radio(
        "Fuente de datos de Strava",
        ["📁 Excel manual (legado)", "🔄 Automático (API Strava)"],
        label_visibility="collapsed",
    )

    archivo_strava = None

    if fuente_datos_strava == "📁 Excel manual (legado)":
        archivo_strava = st.file_uploader(
            f"Sube el Excel de Strava de la semana {semanas.texto_rango(INFO_SEMANA)}", type=["xlsx", "xls"])
    else:
        st.caption(f"Se traerán las actividades del {semanas.texto_rango(INFO_SEMANA)}.")

    archivo_plan = st.file_uploader("C. Plan Individual (Opcional)", type=["xlsx", "xls"])
    
    st.divider()
    
    st.header("🎯 2. Metas Globales (Fallback)")
    st.markdown("Aplicables si un atleta no tiene Plan Individual.")
    metas_globales_sidebar = {
        'N_H': st.number_input("Natación - Horas", min_value=0.0, value=3.0, step=0.5),
        'N_S': st.number_input("Natación - Sesiones", min_value=1, value=3, step=1),
        'B_H': st.number_input("Ciclismo - Horas", min_value=0.0, value=5.0, step=0.5),
        'B_S': st.number_input("Ciclismo - Sesiones", min_value=1, value=3, step=1),
        'T_H': st.number_input("Trote - Horas", min_value=0.0, value=3.0, step=0.5),
        'T_S': st.number_input("Trote - Sesiones", min_value=1, value=3, step=1)
    }
    

# -----------------------------------------------------------------------------
# 7.2: INICIALIZACIÓN DEL ESTADO DE SESIÓN (SESSION STATE)
# -----------------------------------------------------------------------------
# Esto es vital para que los botones de guardado y descarga no desaparezcan
# de la pantalla al hacer clic en uno de ellos.
for clave_estado, valor_inicial in {
    'diccionario_entregables': None,
    'info_semana_procesada': None,
    'revision_drive': None,
    'version_previa': 0,
    'registro_previo': None,
    'fusiones_maestro': [],
    'maestro_guardado': False,
    'mantenimiento': None,
}.items():
    if clave_estado not in st.session_state:
        st.session_state[clave_estado] = valor_inicial


def nombre_archivo_semana(prefijo, extension):
    etiqueta = st.session_state['info_semana_procesada']['etiqueta'].replace(' ', '_')
    return f"{prefijo}_{etiqueta}.{extension}"


# -----------------------------------------------------------------------------
# 7.3: EJECUCIÓN PRINCIPAL (BOTÓN DE PROCESAMIENTO)
# -----------------------------------------------------------------------------
# Procesar NO guarda nada en Drive: primero se revisa y después se guarda con
# el botón "Guardar en Drive".
if st.button("🚀 PROCESAR EXCEL Y GENERAR ENTREGABLES", width="stretch"):

    # Verificación de seguridad: en modo Excel manual, se necesita el archivo de Strava.
    # En modo automático, los datos se traen directo de la API, no hace falta el Excel.
    datos_strava_listos = archivo_strava is not None if fuente_datos_strava == "📁 Excel manual (legado)" else True

    if datos_strava_listos:

        with st.spinner("Purificando datos, calculando Adherencia TYM y generando gráficas..."):
            try:
                st.session_state['diccionario_entregables'] = None
                st.session_state['maestro_guardado'] = False

                # --- FASE 1: EXTRACCIÓN (Sección 2) ---
                if fuente_datos_strava == "📁 Excel manual (legado)":
                    df_datos_reales = procesar_strava_excel(archivo_strava)
                    fuente_texto = "Excel manual"
                else:
                    import strava_sync
                    df_datos_reales, errores_conexion = strava_sync.traer_datos_semana_automatico(
                        INFO_SEMANA['lunes'], INFO_SEMANA['domingo'])

                    if errores_conexion:
                        with st.expander(f"⚠️ {len(errores_conexion)} atleta(s) con problemas de conexión a Strava", expanded=True):
                            for nombre_atleta, mensaje_error in errores_conexion:
                                st.warning(f"**{nombre_atleta}**: {mensaje_error}")

                    if df_datos_reales.empty:
                        raise ValueError("No se pudo traer datos de ningún atleta conectado. Revisa la bóveda.")

                    df_datos_reales = sanear_metricas_strava(limpiar_filas_semana(df_datos_reales))
                    fuente_texto = "API Strava"
                    st.info(f"✅ Se trajeron datos automáticos de {len(df_datos_reales)} atleta(s) conectado(s), semana {semanas.texto_rango(INFO_SEMANA)}.")

                df_datos_plan = procesar_plan_individual(archivo_plan)

                # --- FASE 2: CÁLCULO DE KPI (Sección 4) ---
                df_calculado_kpi = calcular_kpis_tym(df_datos_reales, df_datos_plan, metas_globales_sidebar)

                # --- FASE 3: CONSOLA DE AUDITORÍA (DEBUG VISUAL) ---
                with st.expander("🕵️‍♂️ CONSOLA DE AUDITORÍA (VERIFICAR ANTES DE GUARDAR)", expanded=True):
                    st.markdown("**1. Lectura Pura de Strava (Mins Reales Extraídos):**")
                    st.dataframe(df_calculado_kpi[['Deportista', 'N_Mins_Real', 'B_Mins_Real', 'R_Mins_Real', 'T_Mins_Real']].head(10))

                    st.markdown("**2. Cálculo de KPIs (Adherencia):**")
                    st.dataframe(df_calculado_kpi[['Deportista', 'TPI_Natacion', 'TPI_Ciclismo', 'TPI_Trote', 'TPI_Global', 'Es_Completo']].head(10))

                    if fuente_datos_strava != "📁 Excel manual (legado)":
                        st.markdown("**3. Datos nuevos traídos desde Strava:**")
                        columnas_nuevas = [c for c in [
                            'Deportista', 'N_Km_Real', 'B_Km_Real', 'R_Km_Real',
                            'B_Salida_Mas_Larga_Km', 'R_Salida_Mas_Larga_Km',
                            'B_Vel_Prom_Kmh', 'B_Vel_Max_Kmh', 'R_Vel_Prom_Kmh', 'R_Vel_Max_Kmh',
                            'B_Desnivel_M', 'R_Desnivel_M',
                            'Pulso_Promedio', 'Pulso_Maximo', 'Potencia_Promedio', 'Potencia_Maxima',
                        ] if c in df_calculado_kpi.columns]
                        st.dataframe(df_calculado_kpi[columnas_nuevas].head(10))

                # --- FASE 4: LECTURA DEL MAESTRO Y ACTUALIZACIÓN EN MEMORIA (Sección 5) ---
                import drive_storage
                with st.spinner("Descargando el Maestro Histórico desde Google Drive..."):
                    buffer_maestro_drive, revision_drive = drive_storage.descargar_maestro_desde_drive()
                diccionario_maestro_original = pd.read_excel(buffer_maestro_drive, sheet_name=None)

                version_previa, fila_registro = info_version_semana(diccionario_maestro_original, INFO_SEMANA['etiqueta'])
                fusiones_maestro = []
                diccionario_maestro_actualizado = actualizar_maestro_tym(
                    diccionario_maestro_original,
                    df_calculado_kpi,
                    INFO_SEMANA,
                    fuente=fuente_texto,
                    registro_fusiones=fusiones_maestro,
                )

                # --- FASE 5: GENERACIÓN DE ENTREGABLES SEPARADOS (Sección 6) ---
                st.session_state['diccionario_entregables'] = generar_entregables_separados(
                    df_calculado_kpi,
                    diccionario_maestro_actualizado,
                    INFO_SEMANA,
                    diccionario_maestro_original,
                )
                st.session_state['info_semana_procesada'] = dict(INFO_SEMANA)
                st.session_state['revision_drive'] = revision_drive
                st.session_state['version_previa'] = version_previa
                st.session_state['registro_previo'] = None if fila_registro is None else fila_registro.to_dict()
                st.session_state['fusiones_maestro'] = fusiones_maestro

                st.success("✅ Procesamiento completado. Revisa la consola y los archivos; "
                           "el Maestro TODAVÍA NO se ha guardado en Drive.")

            except Exception as error_critico:
                st.error(f"❌ Error crítico durante el procesamiento: {str(error_critico)}")
    else:
        st.warning("⚠️ Debes cargar el Excel semanal de Strava en el panel lateral para iniciar.")

# -----------------------------------------------------------------------------
# 7.4: GUARDADO EN DRIVE Y DESCARGAS
# -----------------------------------------------------------------------------
if st.session_state['diccionario_entregables'] is not None:
    info_procesada = st.session_state['info_semana_procesada']
    etiqueta_procesada = info_procesada['etiqueta']
    version_previa = st.session_state['version_previa']

    st.markdown(f"### 📌 {etiqueta_procesada} — {semanas.texto_rango(info_procesada)}")

    if version_previa > 0:
        registro_previo = st.session_state['registro_previo'] or {}
        detalle_previo = ""
        if registro_previo.get('Procesado el'):
            detalle_previo = f", procesada el {registro_previo.get('Procesado el')}"
        st.warning(f"⚠️ **{etiqueta_procesada} ya existe en el Maestro** (versión {version_previa}{detalle_previo}). "
                   f"Si guardas, se reemplazará por la versión {version_previa + 1}. "
                   f"La versión anterior queda respaldada en el historial de versiones de Drive.")

    if st.session_state['fusiones_maestro']:
        with st.expander(f"🧹 Se fusionaron {len(st.session_state['fusiones_maestro'])} filas duplicadas del Maestro"):
            st.dataframe(pd.DataFrame(st.session_state['fusiones_maestro']), width="stretch")

    if not st.session_state['maestro_guardado']:
        confirmado = True
        if version_previa > 0:
            confirmado = st.checkbox(f"Confirmo reemplazar {etiqueta_procesada} en el Maestro")
        if st.button("💾 Guardar Maestro en Drive", type="primary", disabled=not confirmado, width="stretch"):
            import drive_storage
            try:
                with st.spinner("Guardando el Maestro actualizado en Google Drive..."):
                    drive_storage.subir_maestro_a_drive(
                        st.session_state['diccionario_entregables']['excel_maestro'],
                        revision_esperada=st.session_state['revision_drive'],
                    )
                st.session_state['maestro_guardado'] = True
                st.session_state['mantenimiento'] = None
                st.rerun()
            except Exception as error_guardado:
                st.error(f"❌ No se guardó el Maestro: {error_guardado}")
    else:
        st.success(f"✅ {etiqueta_procesada} quedó guardada en el Maestro de Drive.")

    st.markdown("### 📥 Descarga de Archivos Procesados")

    columna_excel, columna_word, columna_zip = st.columns(3)

    with columna_excel:
        st.download_button(
            label="📊 1. Descargar Maestro Actualizado (.xlsx)",
            data=st.session_state['diccionario_entregables']['excel_maestro'],
            file_name=nombre_archivo_semana("01_Estadisticas_TYM", "xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch"
        )

    with columna_word:
        st.download_button(
            label="📄 2. Descargar Reporte Grupal (.docx)",
            data=st.session_state['diccionario_entregables']['word_grupal'],
            file_name=nombre_archivo_semana("02_Reporte_General", "docx"),
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            width="stretch"
        )

    with columna_zip:
        st.download_button(
            label="🗂️ 3. Descargar Fichas Individuales (.zip)",
            data=st.session_state['diccionario_entregables']['zip_fichas'],
            file_name=nombre_archivo_semana("03_Fichas_Individuales", "zip"),
            mime="application/zip",
            width="stretch"
        )

# -----------------------------------------------------------------------------
# 7.5: MANTENIMIENTO DEL MAESTRO (CORREGIR NÚMEROS DE SEMANA)
# -----------------------------------------------------------------------------
st.divider()
with st.expander("🛠️ Mantenimiento del Maestro: renombrar o borrar una semana"):
    st.caption("Para corregir semanas que quedaron con el número equivocado. Cada cambio se guarda "
               "en Drive y la versión anterior queda respaldada en el historial de versiones.")

    if st.button("📂 Cargar semanas del Maestro"):
        import drive_storage
        try:
            buffer_mant, revision_mant = drive_storage.descargar_maestro_desde_drive()
            st.session_state['mantenimiento'] = {
                'maestro': pd.read_excel(buffer_mant, sheet_name=None),
                'revision': revision_mant,
            }
        except Exception as error_mant:
            st.error(f"❌ No se pudo leer el Maestro: {error_mant}")

    datos_mant = st.session_state['mantenimiento']
    if datos_mant is not None:
        maestro_mant = datos_mant['maestro']
        etiquetas_mant = set()
        for nombre_hoja_mant, df_mant in maestro_mant.items():
            if es_columna_semana(nombre_hoja_mant):
                etiquetas_mant.add(str(nombre_hoja_mant).strip())
            etiquetas_mant.update(str(c).strip() for c in df_mant.columns if es_columna_semana(c))
        etiquetas_mant = sorted(etiquetas_mant, key=clave_orden, reverse=True)

        _, df_registro_mant = buscar_hoja(maestro_mant, HOJA_REGISTRO_SEMANAS)
        if df_registro_mant is not None:
            st.markdown("**Registro de semanas procesadas:**")
            st.dataframe(df_registro_mant, width="stretch", hide_index=True)

        def guardar_maestro_mantenimiento(dict_nuevo, mensaje_ok):
            import drive_storage
            buffer_nuevo = escribir_maestro_excel(dict_nuevo)
            drive_storage.subir_maestro_a_drive(buffer_nuevo, revision_esperada=datos_mant['revision'])
            st.session_state['mantenimiento'] = None
            st.success(mensaje_ok)

        col_renombrar, col_borrar = st.columns(2)
        with col_renombrar:
            st.markdown("**Renombrar semana**")
            origen_mant = st.selectbox("Semana actual", etiquetas_mant, key="mant_origen")
            destino_mant = st.text_input("Nuevo nombre (ej: Sem 50)", key="mant_destino")
            confirmar_renombrar = st.checkbox("Confirmo el cambio de nombre", key="mant_conf_ren")
            if st.button("✏️ Renombrar y guardar en Drive", disabled=not (confirmar_renombrar and destino_mant)):
                try:
                    destino_normalizado = semanas.parsear_etiqueta(destino_mant)
                    if destino_normalizado is None:
                        raise ValueError("Escribe la semana como 'Sem 50' (o 'Sem 01-2027' para otro año).")
                    destino_final = semanas.etiqueta_semana(*destino_normalizado)
                    nuevo = renombrar_semana_maestro(maestro_mant, origen_mant, destino_final)
                    guardar_maestro_mantenimiento(nuevo, f"✅ {origen_mant} ahora es {destino_final}.")
                except Exception as error_ren:
                    st.error(f"❌ {error_ren}")

        with col_borrar:
            st.markdown("**Borrar semana**")
            borrar_mant = st.selectbox("Semana a borrar", etiquetas_mant, key="mant_borrar")
            confirmar_borrar = st.checkbox("Confirmo borrar esta semana del Maestro", key="mant_conf_bor")
            if st.button("🗑️ Borrar y guardar en Drive", disabled=not confirmar_borrar):
                try:
                    nuevo = borrar_semana_maestro(maestro_mant, borrar_mant)
                    guardar_maestro_mantenimiento(nuevo, f"✅ {borrar_mant} fue borrada del Maestro.")
                except Exception as error_bor:
                    st.error(f"❌ {error_bor}")
