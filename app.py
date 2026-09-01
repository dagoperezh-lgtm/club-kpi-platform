# *****************************************************************************
# SECCIÓN 1: NÚCLEO DE NORMALIZACIÓN Y CONVERSIÓN (VERSIÓN EXTENDIDA HH:MM)
# *****************************************************************************
# Esta sección garantiza que los nombres de los deportistas coincidan 
# perfectamente (MatchKey) y que los tiempos de entrenamiento se conviertan 
# a minutos numéricos para poder calcular los KPIs de adherencia (TPI).

import streamlit as st
import pandas as pd
import numpy as np
import re
import io
import zipfile
import unicodedata
import random
from datetime import time, datetime
from zoneinfo import ZoneInfo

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
    nombre_limpio_final = "".join([c for c in nombre_normalizado_nfkd if not unicodedata.combining(c)])
    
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
    if pd.isna(valor):
        return 0
        
    # SALVAVIDAS CRÍTICO 1: Manejo nativo de objetos Timedelta de Pandas
    # Esto evita el fallo de "0 days 02:30:00" que arrojaba ceros en las versiones previas
    if isinstance(valor, pd.Timedelta):
        return int(valor.total_seconds() // 60)
    
    # SALVAVIDAS CRÍTICO 2: El valor es un decimal de Excel (ej: 0.5 equivale a 12 horas)
    # Excel guarda el tiempo como una fracción del día (1.0 = 24h)
    if isinstance(valor, (float, int)):
        if valor == 0:
            return 0
        if valor < 1 and valor > 0:
            return int(round(valor * 1440))
        return int(valor)
        
    # SALVAVIDAS 3: El valor ya es un objeto de tiempo de Python (datetime.time)
    if isinstance(valor, (time, datetime)):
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
    horas = int(minutos // 60)
    minutos_restantes = int(minutos % 60)
    
    # Entrega formato 02:30 (sin los segundos finales)
    return f"{horas:02d}:{minutos_restantes:02d}"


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
    
    return df_limpio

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

def reiniciar_historial_frases():
    global HISTORIAL_FRASES_ATLETA
    HISTORIAL_FRASES_ATLETA = {}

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
    global PILAS_COMENTARIOS
    if clave not in PILAS_COMENTARIOS or not PILAS_COMENTARIOS[clave]:
        temp = [str(f) for f in pool_frases]
        random.shuffle(temp)
        PILAS_COMENTARIOS[clave] = temp

    if atleta is None:
        return PILAS_COMENTARIOS[clave].pop()

    # Modo con memoria por atleta: evita repetirle la misma frase dos veces
    # dentro de este mismo reporte, aunque la pila ya se haya barajado de nuevo.
    usadas = HISTORIAL_FRASES_ATLETA.setdefault(atleta, {}).setdefault(clave, set())
    pila = PILAS_COMENTARIOS[clave]
    for i in range(len(pila) - 1, -1, -1):
        if pila[i] not in usadas:
            frase = pila.pop(i)
            usadas.add(frase)
            return frase

    # Todo lo que quedaba en la pila ya se le entregó a este atleta antes:
    # se repone la pila completa y se reintenta.
    temp = [str(f) for f in pool_frases]
    random.shuffle(temp)
    PILAS_COMENTARIOS[clave] = temp
    for i in range(len(temp) - 1, -1, -1):
        if temp[i] not in usadas:
            frase = temp.pop(i)
            usadas.add(frase)
            return frase

    # El pool es más chico que la cantidad de veces que este atleta aparece
    # en el reporte: ya usó todas las frases disponibles, se acepta repetir.
    frase = temp.pop()
    usadas.add(frase)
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
        "{atleta} estrena su historial en MetriKM. Bienvenido al seguimiento semanal.",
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
        "Bienvenido al seguimiento semanal. Este registro es el punto de partida de tu historial personal.",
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
        "En zona amarilla de TPI. Bien encaminado, con espacio para ajustar la próxima semana.",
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
        "Zona amarilla de TPI. Bien encaminado, sin llegar al tope. La próxima semana tienes el dato.",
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
        "No apareció en el registro esta semana. Esperamos verlo de vuelta pronto.",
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

    if rank_posicion == 1 and destino == 'grupal':
        comentario_final = f"🏆 {comentario_final}"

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
# SECCIÓN 5: MOTOR DE PERSISTENCIA Y ACTUALIZACIÓN DEL MAESTRO (FASE 1 - EXPANDIDA)
# *****************************************************************************
# Esta sección actualiza el libro Excel Histórico preservando las semanas
# anteriores. Implementa un blindaje contra columnas duplicadas (sufijos _x, _y),
# aplica la conversión a formato HH:MM estricto, reordena las columnas de 
# semanas, inyecta la hoja de KPIs, redondea el CV a 2 decimales y aplica
# un ordenamiento estricto y jerárquico a las pestañas del archivo final.
# NUEVO: Genera y actualiza automáticamente la hoja 'Histórico_TPI'.
# NUEVO (Fase 3a): Mantiene la hoja 'Records_Club' con la mejor marca
# histórica de cada métrica (tiempo, distancia, velocidad, desnivel, TPI),
# junto al atleta y el mes/año en que se logró.

MESES_ES = {
    1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril', 5: 'Mayo', 6: 'Junio',
    7: 'Julio', 8: 'Agosto', 9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
}

# (nombre_a_mostrar, columna_en_df_semana_actual, tipo_de_dato)
# tipo_de_dato: 'tiempo' (HH:MM) | 'porcentaje' (XX.X%) | 'km' | 'kmh' | 'm'
METRICAS_RECORD = [
    ('TPI Global', 'TPI_Global', 'porcentaje'),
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


def actualizar_hoja_records(dict_dfs_originales, df_semana_actual, etiqueta_semana):
    """
    Mantiene la hoja 'Records_Club': la mejor marca histórica lograda en
    cada métrica, con el atleta, la fecha exacta en que se logró y la
    etiqueta de semana (ej. 'Sem 34') del procesamiento que la estableció.
    Solo se actualiza si el valor de esta semana supera al récord ya
    guardado; si esta semana no trae el dato (ej. modo Excel manual para
    una métrica nueva), el récord existente se conserva intacto.

    'Semana_Record' es la señal exacta de "¿se batió justo en este
    procesamiento?": se fija aquí, en el momento de la comparación, en
    vez de inferirse después comparando meses (lo que hacía que un récord
    de una semana anterior del mismo mes calendario reapareciera como
    "¡NUEVO RÉCORD!" en cada reporte siguiente).
    """
    nombre_normalizado_buscado = clean_string('Records_Club')
    hoja_existente = None
    for nombre_real, df_hoja in dict_dfs_originales.items():
        if clean_string(nombre_real) == nombre_normalizado_buscado:
            hoja_existente = df_hoja
            break

    registros_previos = {}
    if hoja_existente is not None:
        for _, fila in hoja_existente.iterrows():
            registros_previos[fila.get('Métrica')] = {
                'valor_numerico': fila.get('Valor_Numerico'),
                'valor_mostrado': fila.get('Récord'),
                'deportista': fila.get('Deportista'),
                'fecha': fila.get('Fecha'),
                'semana': fila.get('Semana_Record'),
            }

    ahora = datetime.now(ZoneInfo("America/Santiago"))
    fecha_actual = f"{ahora.day} de {MESES_ES[ahora.month].lower()} de {ahora.year}"

    filas_finales = []
    for nombre_metrica, columna, tipo in METRICAS_RECORD:
        record_previo = registros_previos.get(nombre_metrica)

        if columna not in df_semana_actual.columns:
            # Esta semana no trae este dato; se conserva el récord previo tal cual (si existe)
            if record_previo is not None:
                filas_finales.append({
                    'Métrica': nombre_metrica, 'Récord': record_previo['valor_mostrado'],
                    'Valor_Numerico': record_previo['valor_numerico'],
                    'Deportista': record_previo['deportista'], 'Fecha': record_previo['fecha'],
                    'Semana_Record': record_previo['semana'],
                })
            continue

        serie_semana = pd.to_numeric(df_semana_actual[columna], errors='coerce').fillna(0)
        serie_semana_positiva = serie_semana[serie_semana > 0]

        valor_previo = record_previo['valor_numerico'] if record_previo else None
        valor_max_semana = None
        deportista_max_semana = None
        if not serie_semana_positiva.empty:
            idx_max = serie_semana_positiva.idxmax()
            valor_max_semana = serie_semana_positiva.loc[idx_max]
            deportista_max_semana = df_semana_actual.loc[idx_max, 'Deportista']

        if valor_max_semana is not None and (valor_previo is None or valor_max_semana > valor_previo):
            filas_finales.append({
                'Métrica': nombre_metrica,
                'Récord': formatear_valor_record(valor_max_semana, tipo),
                'Valor_Numerico': round(float(valor_max_semana), 4),
                'Deportista': deportista_max_semana,
                'Fecha': fecha_actual,
                'Semana_Record': etiqueta_semana,
            })
        elif record_previo is not None:
            filas_finales.append({
                'Métrica': nombre_metrica, 'Récord': record_previo['valor_mostrado'],
                'Valor_Numerico': record_previo['valor_numerico'],
                'Deportista': record_previo['deportista'], 'Fecha': record_previo['fecha'],
                'Semana_Record': record_previo['semana'],
            })
        # Si no hay valor esta semana y tampoco había récord previo, todavía no hay
        # récord para esa métrica: no se agrega fila (evita mostrar un 0 falso).

    return pd.DataFrame(filas_finales)


def calcular_siguiente_etiqueta_semana(dict_dfs_maestro):
    """
    Revisa todas las hojas del Maestro y busca el número de semana más alto
    ya guardado en columnas con formato 'Sem XX'. Devuelve la etiqueta de
    la semana siguiente (ej: si la más alta guardada es 'Sem 32', devuelve
    'Sem 33'). Si el Maestro todavía no tiene ninguna semana, empieza en
    'Sem 01'.
    """
    patron_semana = re.compile(r'^SEM\s*(\d+)$', re.IGNORECASE)
    numero_maximo = 0
    for df_hoja in dict_dfs_maestro.values():
        for columna in df_hoja.columns:
            coincidencia = patron_semana.match(str(columna).strip())
            if coincidencia:
                numero_maximo = max(numero_maximo, int(coincidencia.group(1)))
    return f"Sem {numero_maximo + 1:02d}"


def actualizar_maestro_tym(dict_dfs_originales, df_semana_actual, etiqueta_semana):
    """
    Actualiza hoja por hoja el archivo Maestro.
    Garantiza que la información se indexe correctamente a cada atleta
    y que la historia no se borre ni se convierta en ceros, formateando todo a HH:MM.
    """
    dict_dfs_actualizados = {}

    # --- NUEVA EXPANSIÓN: ASEGURAR EXISTENCIA DE LA HOJA HISTÓRICO TPI ---
    # Verificamos si ya existe una hoja para el histórico de adherencia
    hoja_tpi_existente = any(clean_string(k) in ['HISTORICO_TPI', 'HISTÓRICO_TPI', 'HISTORICOTPI'] for k in dict_dfs_originales.keys())

    if not hoja_tpi_existente:
        # Si no existe, la creamos como una hoja base con los deportistas de la semana actual
        df_historico_tpi = pd.DataFrame()
        df_historico_tpi['Deportista'] = df_semana_actual['Deportista']
        dict_dfs_originales['Histórico_TPI'] = df_historico_tpi

    # --- NUEVA EXPANSIÓN (Fase 3a): HOJAS DE HISTÓRICO DE MÉTRICAS NUEVAS ---
    # Solo se crean si esta semana viene con datos automáticos de Strava
    # (columnas de distancia/velocidad/desnivel). En modo Excel manual esas
    # columnas no existen, así que estas hojas simplemente no se tocan.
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
    nombres_hojas_existentes_normalizados = {clean_string(k) for k in dict_dfs_originales.keys()}
    for nombre_hoja_bonito, columna_datos in HOJAS_METRICAS_NUEVAS:
        if columna_datos not in df_semana_actual.columns:
            continue  # esta semana no trajo el dato (modo Excel manual), no crear la hoja
        if clean_string(nombre_hoja_bonito) in nombres_hojas_existentes_normalizados:
            continue  # ya existe, se actualizará con el resto del histórico
        df_hoja_nueva = pd.DataFrame()
        df_hoja_nueva['Deportista'] = df_semana_actual['Deportista']
        df_hoja_nueva['Promedio'] = 0.0
        dict_dfs_originales[nombre_hoja_bonito] = df_hoja_nueva

    # 1. Mapeo Extendido de Disciplinas (Sincronización de Pestañas)
    # Cada entrada es (columna_en_df_semana_actual, tipo_de_dato):
    #   'tiempo'     -> minutos, se muestra como HH:MM
    #   'porcentaje' -> TPI/CV, se guarda como fracción (0-1.15) con 2 decimales
    #   'numero'     -> km, km/h, metros de desnivel: número con 2 decimales, sin conversión
    mapeo_hojas_a_datos = {
        'TIEMPO TOTAL': ('T_Mins_Real', 'tiempo'),
        'NATACION': ('N_Mins_Real', 'tiempo'),
        'NATACIÓN': ('N_Mins_Real', 'tiempo'),
        'BICICLETA': ('B_Mins_Real', 'tiempo'),
        'CICLISMO': ('B_Mins_Real', 'tiempo'),
        'TROTE': ('R_Mins_Real', 'tiempo'),
        'RUNNING': ('R_Mins_Real', 'tiempo'),
        'CV': ('TPI_Global', 'porcentaje'),
        'HISTORICO_TPI': ('TPI_Global', 'porcentaje'),
        'HISTÓRICO_TPI': ('TPI_Global', 'porcentaje'),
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

    # Normalizamos los nombres de las pestañas reales del archivo subido
    hojas_reales_normalizadas = {clean_string(nombre): nombre for nombre in dict_dfs_originales.keys()}

    # Diccionario para mapear MatchKey a Nombres reales de la semana actual (Para atletas nuevos)
    mapeo_nombres_nuevos = df_semana_actual.set_index('MatchKey')['Deportista'].to_dict()

    # 2. Bucle de Procesamiento: Hoja por Hoja
    for nombre_hoja_original in dict_dfs_originales.keys():
        nombre_normalizado = clean_string(nombre_hoja_original)

        # Verificamos si la pestaña actual es una disciplina a actualizar
        if nombre_normalizado in mapeo_hojas_a_datos:
            columna_datos_a_extraer, tipo_dato = mapeo_hojas_a_datos[nombre_normalizado]

            if columna_datos_a_extraer not in df_semana_actual.columns:
                # La semana actual no trae este dato (ej: hoja de una métrica nueva
                # pero esta semana se procesó en modo Excel manual). Se deja la
                # hoja tal cual estaba, sin agregar una columna vacía.
                dict_dfs_actualizados[nombre_hoja_original] = dict_dfs_originales[nombre_hoja_original]
                continue

            df_hoja_historia = dict_dfs_originales[nombre_hoja_original].copy()

            # --- IDENTIFICACIÓN DEL DEPORTISTA ---
            col_identidad_maestro = 'Nombre' if 'Nombre' in df_hoja_historia.columns else \
                                   ('Deportista' if 'Deportista' in df_hoja_historia.columns else df_hoja_historia.columns[0])

            # Generamos la llave maestra (MatchKey) para un cruce seguro
            df_hoja_historia['MatchKey'] = df_hoja_historia[col_identidad_maestro].apply(clean_string)

            # --- BLINDAJE ANTI-DUPLICADOS Y LIMPIEZA DE BASURA ---
            columnas_basura = [c for c in df_hoja_historia.columns if etiqueta_semana in str(c) or str(c).endswith('_x') or str(c).endswith('_y')]
            if columnas_basura:
                df_hoja_historia = df_hoja_historia.drop(columns=columnas_basura)

            # --- SALVACIÓN Y PURIFICACIÓN DEL HISTORIAL ---
            columnas_semanas_viejas = [c for c in df_hoja_historia.columns if str(c).startswith('Sem')]

            for col_vieja in columnas_semanas_viejas:
                if tipo_dato == 'tiempo':
                    df_hoja_historia[col_vieja] = df_hoja_historia[col_vieja].apply(to_mins)
                else:
                    # TPI/CV y métricas nuevas (km, km/h, desnivel): numérico con 2 decimales
                    df_hoja_historia[col_vieja] = pd.to_numeric(df_hoja_historia[col_vieja], errors='coerce').fillna(0.0).round(2)

            # --- PREPARACIÓN DE LA NOVEDAD (DATOS DE LA SEMANA) ---
            df_novedad = df_semana_actual[['MatchKey', columna_datos_a_extraer]].copy()

            if tipo_dato == 'tiempo':
                df_novedad[etiqueta_semana] = df_novedad[columna_datos_a_extraer]
            elif tipo_dato == 'porcentaje':
                # La novedad de TPI/CV se guarda como fracción, redondeada a 2 decimales
                df_novedad[etiqueta_semana] = (df_novedad[columna_datos_a_extraer] / 100.0).round(2)
            else:
                # Métricas nuevas: número tal cual (km, km/h, metros), redondeado a 2 decimales
                df_novedad[etiqueta_semana] = pd.to_numeric(df_novedad[columna_datos_a_extraer], errors='coerce').fillna(0.0).round(2)

            # Eliminamos duplicados
            df_novedad = df_novedad.drop_duplicates(subset=['MatchKey'], keep='first')

            # --- UNIÓN DEL HISTÓRICO CON LA NOVEDAD ---
            df_actualizado = pd.merge(
                df_hoja_historia,
                df_novedad[['MatchKey', etiqueta_semana]],
                on='MatchKey',
                how='outer'
            )

            df_actualizado[etiqueta_semana] = df_actualizado[etiqueta_semana].fillna(0.0)

            # --- GESTIÓN DE ATLETAS NUEVOS ---
            mask_nuevos = df_actualizado[col_identidad_maestro].isna()
            df_actualizado.loc[mask_nuevos, col_identidad_maestro] = df_actualizado.loc[mask_nuevos, 'MatchKey'].map(mapeo_nombres_nuevos)

            for col_vieja in columnas_semanas_viejas:
                df_actualizado[col_vieja] = df_actualizado[col_vieja].fillna(0.0)

            # --- ORDENAMIENTO DE COLUMNAS DE SEMANAS ---
            columnas_fijas = [c for c in df_actualizado.columns if not str(c).startswith('Sem')]
            columnas_temporales = sorted([c for c in df_actualizado.columns if str(c).startswith('Sem')])
            df_actualizado = df_actualizado[columnas_fijas + columnas_temporales]

            # --- RECALCULO DE MÉTRICAS (TIEMPO ACUMULADO) ---
            columnas_todas_semanas = [c for c in df_actualizado.columns if str(c).startswith('Sem')]

            if tipo_dato == 'tiempo':
                if 'Tiempo Acumulado' in df_actualizado.columns:
                    df_actualizado['Tiempo Acumulado'] = df_actualizado[columnas_todas_semanas].sum(axis=1)

                if 'Promedio' in df_actualizado.columns:
                    df_actualizado['Promedio'] = df_actualizado[columnas_todas_semanas].mean(axis=1)
            else:
                # TPI/CV y métricas nuevas: promedio histórico redondeado a 2 decimales
                if 'Promedio' in df_actualizado.columns:
                    df_actualizado['Promedio'] = df_actualizado[columnas_todas_semanas].mean(axis=1).round(2)

            # --- CONVERSIÓN VISUAL FINAL (DE MINUTOS A FORMATO HH:MM) ---
            if tipo_dato == 'tiempo':
                columnas_a_formatear = columnas_todas_semanas.copy()
                if 'Tiempo Acumulado' in df_actualizado.columns: columnas_a_formatear.append('Tiempo Acumulado')
                if 'Promedio' in df_actualizado.columns: columnas_a_formatear.append('Promedio')

                for col_fmt in columnas_a_formatear:
                    df_actualizado[col_fmt] = df_actualizado[col_fmt].apply(to_hhmm_display)

            # Guardamos la pestaña actualizada
            dict_dfs_actualizados[nombre_hoja_original] = df_actualizado.drop(columns=['MatchKey'], errors='ignore')

        else:
            dict_dfs_actualizados[nombre_hoja_original] = dict_dfs_originales[nombre_hoja_original]

    # --- INYECCIÓN DEL KPI DE ADHERENCIA EN EL EXCEL ---
    df_kpi_excel = df_semana_actual[['Deportista', 'TPI_Global', 'TPI_Natacion', 'TPI_Ciclismo', 'TPI_Trote', 'Es_Completo']].copy()
    
    for col_tpi in ['TPI_Global', 'TPI_Natacion', 'TPI_Ciclismo', 'TPI_Trote']:
        df_kpi_excel[col_tpi] = df_kpi_excel[col_tpi].apply(lambda x: f"{x:.1f}%" if pd.notna(x) else "0.0%")
        
    df_kpi_excel['Es_Completo'] = df_kpi_excel['Es_Completo'].apply(lambda x: "Sí" if x else "No")
    
    df_kpi_excel = df_kpi_excel.rename(columns={
        'Deportista': 'Nombre del Deportista',
        'TPI_Global': 'Adherencia Global',
        'TPI_Natacion': 'Adherencia Natación',
        'TPI_Ciclismo': 'Adherencia Ciclismo',
        'TPI_Trote': 'Adherencia Trote',
        'Es_Completo': f'Completó Plan ({etiqueta_semana})'
    })

    # --- NUEVA EXPANSIÓN: CREACIÓN DE LA HOJA CRUDA DE LA SEMANA ---
    df_hoja_semana = df_semana_actual[['Deportista', 'N_Mins_Real', 'B_Mins_Real', 'R_Mins_Real', 'T_Mins_Real']].copy()
    for col_tiempo in ['N_Mins_Real', 'B_Mins_Real', 'R_Mins_Real', 'T_Mins_Real']:
        df_hoja_semana[col_tiempo] = df_hoja_semana[col_tiempo].apply(to_hhmm_display)
        
    df_hoja_semana = df_hoja_semana.rename(columns={
        'Deportista': 'Nombre del Deportista',
        'N_Mins_Real': 'Natación',
        'B_Mins_Real': 'Bicicleta',
        'R_Mins_Real': 'Trote',
        'T_Mins_Real': 'Tiempo Total'
    })

    # --- NUEVA EXPANSIÓN (Fase 3a): ACTUALIZACIÓN DE LA HOJA DE RÉCORDS ---
    df_records_club = actualizar_hoja_records(dict_dfs_originales, df_semana_actual, etiqueta_semana)
    if not df_records_club.empty:
        dict_dfs_actualizados['Records_Club'] = df_records_club

    # --- ORDENAMIENTO ESTRICTO DE PESTAÑAS FINALES (JERARQUÍA Y DESCENDENTE) ---
    dict_final_ordenado = {}
    
    # Insertamos temporalmente las nuevas hojas para el escaneo
    dict_dfs_actualizados['KPI_Adherencia_TPI'] = df_kpi_excel
    dict_dfs_actualizados[etiqueta_semana] = df_hoja_semana
    
    # Jerarquía exacta solicitada
    orden_jerarquia = [
        'NUMEROS DE SEMANA', 'NUMERO DE SEMANA', 'SEMANAS', 'CALENDARIO',
        'TIEMPO TOTAL',
        'NATACION', 'NATACIÓN',
        'BICICLETA', 'CICLISMO',
        'TROTE', 'RUNNING',
        'CV',
        'HISTORICO_TPI', 'HISTÓRICO_TPI', 'HISTORICOTPI',
        'KPI_ADHERENCIA_TPI',
        'DISTANCIA_NATACION', 'DISTANCIA_CICLISMO', 'DISTANCIA_TROTE',
        'SALIDA_MAS_LARGA_CICLISMO', 'SALIDA_MAS_LARGA_TROTE',
        'VELOCIDAD_PROM_CICLISMO', 'VELOCIDAD_PROM_TROTE',
        'VELOCIDAD_MAX_CICLISMO', 'VELOCIDAD_MAX_TROTE',
        'DESNIVEL_CICLISMO', 'DESNIVEL_TROTE',
        'RECORDS_CLUB',
    ]
    
    claves_base_ordenadas = []
    claves_semanas = []
    claves_otras = []
    
    for clave_real in dict_dfs_actualizados.keys():
        clave_limpia = clean_string(clave_real)
        
        # Aislar las hojas históricas de las semanas (Sem 08, Sem 07...)
        if str(clave_real).strip().upper().startswith('SEM '):
            claves_semanas.append(clave_real)
        else:
            if clave_limpia in orden_jerarquia:
                claves_base_ordenadas.append((orden_jerarquia.index(clave_limpia), clave_real))
            else:
                claves_otras.append(clave_real)
                
    # Ordenar las bases por la jerarquía solicitada
    claves_base_ordenadas.sort(key=lambda x: x[0])
    
    # Ordenar las semanas cronológicamente de forma descendente
    claves_semanas.sort(reverse=True)
    
    # Ensamblar el Excel Final
    for _, clave_real in claves_base_ordenadas:
        dict_final_ordenado[clave_real] = dict_dfs_actualizados[clave_real]
        
    for clave_semana in claves_semanas:
        dict_final_ordenado[clave_semana] = dict_dfs_actualizados[clave_semana]
        
    for clave_otra in claves_otras:
        dict_final_ordenado[clave_otra] = dict_dfs_actualizados[clave_otra]

    return dict_final_ordenado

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

def generar_entregables_separados(df_semanal_procesado, dict_maestro_actualizado, etiqueta_semana):

    # Reinicia la memoria de frases por atleta al comenzar un reporte nuevo,
    # para que la protección contra repetición no arrastre estado de una
    # ejecución anterior (ej. una corrida de pruebas previa).
    reiniciar_historial_frases()

    # =========================================================================
    # FASE 2: PRE-CÁLCULOS MATEMÁTICOS PARA ANÁLISIS COMPARATIVO
    # =========================================================================
    promedio_equipo = {
        'Total': df_semanal_procesado['T_Mins_Real'].mean(),
        'Natacion': df_semanal_procesado['N_Mins_Real'].mean(),
        'Ciclismo': df_semanal_procesado['B_Mins_Real'].mean(),
        'Trote': df_semanal_procesado['R_Mins_Real'].mean()
    }

    # NUEVO (Fase 3c): promedios de equipo para las métricas nuevas — solo se
    # calculan si esta semana trae esos datos (modo automático).
    for clave_equipo, columna_equipo in [
        ('VelPromCiclismo', 'B_Vel_Prom_Kmh'), ('DesnivelCiclismo', 'B_Desnivel_M'),
        ('VelPromTrote', 'R_Vel_Prom_Kmh'), ('DesnivelTrote', 'R_Desnivel_M'),
    ]:
        if columna_equipo in df_semanal_procesado.columns:
            promedio_equipo[clave_equipo] = df_semanal_procesado[columna_equipo].mean()

    def obtener_media_historica_numerica(deportista_matchkey, hoja_maestro):
        """Igual que obtener_media_historica, pero para métricas numéricas
        nuevas (km, km/h, m) que NO deben pasar por to_mins()."""
        df_hoja = None
        hoja_limpia = clean_string(hoja_maestro)
        for key_real in dict_maestro_actualizado.keys():
            if clean_string(key_real) == hoja_limpia:
                df_hoja = dict_maestro_actualizado[key_real]
                break
        if df_hoja is None or df_hoja.empty or 'Promedio' not in df_hoja.columns:
            return 0.0
        col_identidad_maestro = 'Nombre' if 'Nombre' in df_hoja.columns else \
                               ('Deportista' if 'Deportista' in df_hoja.columns else df_hoja.columns[0])
        mask_atleta = df_hoja[col_identidad_maestro].apply(clean_string) == deportista_matchkey
        fila_atleta = df_hoja[mask_atleta]
        if not fila_atleta.empty:
            valor = pd.to_numeric(fila_atleta['Promedio'].values[0], errors='coerce')
            return float(valor) if pd.notna(valor) else 0.0
        return 0.0

    def redactar_comparacion_numerica(valor_real, valor_equipo, valor_historico, formatear_fn):
        diff_equipo = valor_real - valor_equipo
        txt_equipo = "MÁS" if diff_equipo >= 0 else "MENOS"
        diff_hist = valor_real - valor_historico
        txt_hist = "MÁS" if diff_hist >= 0 else "MENOS"
        return (f"Rendiste {formatear_fn(abs(diff_equipo))} {txt_equipo} que el promedio del equipo. "
                f"Vs Tu Media Histórica: {formatear_fn(abs(diff_hist))} {txt_hist}.")

    def calcular_racha_completo(matchkey):
        """Cuenta cuántas semanas consecutivas (incluida esta) el atleta fue
        Triatleta Completo, revisando el historial de las 3 hojas de tiempo."""
        def obtener_serie_semanas(hoja_nombre):
            df_hoja = None
            hoja_limpia = clean_string(hoja_nombre)
            sinonimos_bici = ['BICICLETA', 'CICLISMO']
            sinonimos_trote = ['TROTE', 'RUNNING']
            for key_real in dict_maestro_actualizado.keys():
                key_limpia = clean_string(key_real)
                if key_limpia == hoja_limpia:
                    df_hoja = dict_maestro_actualizado[key_real]
                    break
                elif hoja_limpia in sinonimos_bici and key_limpia in sinonimos_bici:
                    df_hoja = dict_maestro_actualizado[key_real]
                    break
                elif hoja_limpia in sinonimos_trote and key_limpia in sinonimos_trote:
                    df_hoja = dict_maestro_actualizado[key_real]
                    break
            if df_hoja is None or df_hoja.empty:
                return {}
            col_identidad = 'Nombre' if 'Nombre' in df_hoja.columns else \
                           ('Deportista' if 'Deportista' in df_hoja.columns else df_hoja.columns[0])
            mask = df_hoja[col_identidad].apply(clean_string) == matchkey
            fila = df_hoja[mask]
            if fila.empty:
                return {}
            fila = fila.iloc[0]
            columnas_semana = [c for c in df_hoja.columns if str(c).strip().upper().startswith('SEM ')]
            return {c: to_mins(fila[c]) for c in columnas_semana}

        semanas_nat = obtener_serie_semanas('NATACION')
        semanas_bici = obtener_serie_semanas('BICICLETA')
        semanas_trote = obtener_serie_semanas('TROTE')

        columnas_comunes = set(semanas_nat) & set(semanas_bici) & set(semanas_trote)
        if not columnas_comunes:
            return 0

        def numero_semana(col):
            coincidencia = re.search(r'(\d+)', str(col))
            return int(coincidencia.group(1)) if coincidencia else -1

        columnas_ordenadas = sorted(columnas_comunes, key=numero_semana, reverse=True)

        racha = 0
        for col in columnas_ordenadas:
            if semanas_nat.get(col, 0) > 0 and semanas_bici.get(col, 0) > 0 and semanas_trote.get(col, 0) > 0:
                racha += 1
            else:
                break
        return racha

    def obtener_media_historica(deportista_matchkey, hoja_maestro):
        # 1. Búsqueda dinámica de la hoja para superar diferencias de mayúsculas/tildes y sinónimos
        df_hoja = None
        hoja_limpia = clean_string(hoja_maestro)
        
        # Diccionario visual de sinónimos para asegurar cruce exacto
        sinonimos_bici = ['BICICLETA', 'CICLISMO']
        sinonimos_trote = ['TROTE', 'RUNNING']
        
        for key_real in dict_maestro_actualizado.keys():
            key_limpia = clean_string(key_real)
            
            if key_limpia == hoja_limpia:
                df_hoja = dict_maestro_actualizado[key_real]
                break
            elif hoja_limpia in sinonimos_bici and key_limpia in sinonimos_bici:
                df_hoja = dict_maestro_actualizado[key_real]
                break
            elif hoja_limpia in sinonimos_trote and key_limpia in sinonimos_trote:
                df_hoja = dict_maestro_actualizado[key_real]
                break
                
        if df_hoja is None or df_hoja.empty:
            return 0
            
        if 'Promedio' not in df_hoja.columns:
            return 0
            
        # 2. Identificación flexible de la columna de identidad (MatchKey ya no existe aquí)
        col_identidad_maestro = 'Nombre' if 'Nombre' in df_hoja.columns else \
                               ('Deportista' if 'Deportista' in df_hoja.columns else df_hoja.columns[0])
                               
        # 3. Búsqueda del atleta homologando la identidad en tiempo de ejecución
        mask_atleta = df_hoja[col_identidad_maestro].apply(clean_string) == deportista_matchkey
        fila_atleta = df_hoja[mask_atleta]
        
        if not fila_atleta.empty:
            return to_mins(fila_atleta['Promedio'].values[0])
        return 0

    def redactar_comparacion(minutos_reales, minutos_equipo, minutos_historicos):
        diff_equipo = minutos_reales - minutos_equipo
        if diff_equipo >= 0:
            txt_equipo = "MÁS"
        else:
            txt_equipo = "MENOS"
            
        val_equipo = to_hhmm_display(abs(diff_equipo))
        
        diff_hist = minutos_reales - minutos_historicos
        if diff_hist >= 0:
            txt_hist = "MÁS"
        else:
            txt_hist = "MENOS"
            
        val_hist = to_hhmm_display(abs(diff_hist))
        
        texto_final = f"Rendiste {val_equipo} {txt_equipo} que el promedio del equipo. Vs Tu Media Histórica: {val_hist} {txt_hist}."
        return texto_final

    # -------------------------------------------------------------------------
    # NUEVO: HELPER PARA CALCULAR DIFF_HIST POR DISCIPLINA ESPECÍFICA
    # -------------------------------------------------------------------------
    def calcular_diff_hist(fila, matchkey, hoja_maestro, col_real):
        """
        Calcula la diferencia en minutos entre el valor real de esta semana
        y la media histórica del atleta para una disciplina específica.
        Devuelve None si no hay historial previo (primer registro real).
        """
        promedio_mins = obtener_media_historica(matchkey, hoja_maestro)

        # Si el promedio histórico es 0, consideramos que es primer registro
        if promedio_mins == 0:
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
    # 6.1: GENERACIÓN DEL EXCEL MAESTRO ACTUALIZADO
    # =========================================================================
    buffer_excel = io.BytesIO()
    with pd.ExcelWriter(buffer_excel, engine='xlsxwriter') as writer:
        for nombre_hoja, df_hoja in dict_maestro_actualizado.items():
            df_hoja.to_excel(writer, sheet_name=nombre_hoja, index=False)
    buffer_excel.seek(0)
    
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
    
    # --- PÁGINA 1: PORTADA, INTRODUCCIÓN Y DATOS GENERALES ---
    doc_grupal.add_heading(f"Reporte Semanal Club Tym Triatlón \nSemana {num_semana}", 0)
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

    # --- PÁGINA 2: TRIATLETAS COMPLETOS (todos los que cumplen, sin tope fijo) ---
    doc_grupal.add_heading("3. TRIATLETAS COMPLETOS", level=1)
    doc_grupal.add_paragraph("(Entrenamiento registrado en las 3 disciplinas)")
    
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
    
    df_completos = df_semanal_procesado[df_semanal_procesado['Es_Completo'] == True]
    # Sin tope fijo: se listan todos los que efectivamente entrenaron las 3
    # disciplinas esta semana, sean menos o más de 10.
    df_top_completos = df_completos.sort_values(by='T_Mins_Real', ascending=False)
    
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
    for pos, (_, fila) in enumerate(df_top_completos.iterrows(), 1):
        mk = fila['MatchKey']
        diff = calcular_diff_hist(fila, mk, 'TIEMPO TOTAL', 'T_Mins_Real')
        comentario = generar_comentario(fila, 'Completos', pos,
                                        diff_hist_mins=diff, destino='grupal')
        doc_grupal.add_paragraph(f"🏅 {comentario}")
        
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
    df_ranking_tpi = df_elegibles_tpi.sort_values(by='TPI_Global', ascending=False).head(10)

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
    medallas = {1: "🥇", 2: "🥈", 3: "🥉"}
    # PUNTO 4: diff_hist del tiempo total, destino grupal
    for pos, (_, fila) in enumerate(df_ranking_tpi.head(3).iterrows(), 1):
        mk = fila['MatchKey']
        diff = calcular_diff_hist(fila, mk, 'TIEMPO TOTAL', 'T_Mins_Real')
        comentario = generar_comentario(fila, 'TPI', pos,
                                        diff_hist_mins=diff, destino='grupal')
        doc_grupal.add_paragraph(f"{medallas.get(pos, '')} {comentario}")

    doc_grupal.add_paragraph("")
    agregar_nota_record('TPI Global')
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
    
    p_ins = doc_grupal.add_paragraph()
    run_ins_1 = p_ins.add_run("Bici-dependencia Crónica: ")
    run_ins_1.bold = True
    p_ins.add_run("El ciclismo sigue siendo el \"hijo favorito\". Representa la mayor parte del tiempo total del club. Básicamente, si le quitamos las bicicletas a este equipo, el reporte semanal cabría en una servilleta.\n")
    
    run_ins_2 = p_ins.add_run("El \"Efecto Claudio\": ")
    run_ins_2.bold = True
    p_ins.add_run("Una lección magistral de cómo liderar el ciclismo y aun así bajar en el ranking general por el \"pequeño\" detalle de no tocar el agua. Recordatorio amistoso: el Triatlón, por definición, incluye nadar.\n")
    
    run_ins_3 = p_ins.add_run("Resiliencia en el Asfalto: ")
    run_ins_3.bold = True
    p_ins.add_run("Mientras el volumen general bajaba, el trote sacó la cara con registros notables de carrera a pie. Parece que algunos sí desayunaron ganas de correr.\n")
    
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
                
                p_sub = doc_i.add_paragraph(f"Semana de Entrenamiento: {num_semana}")
                p_sub.bold = True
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
    
    return {
        'excel_maestro': buffer_excel,
        'word_grupal': buffer_word_grupal,
        'zip_fichas': buffer_zip_fichas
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

# --- Cabecera Principal (Logos y Título) ---
col_izq, col_centro, col_der = st.columns([1, 6, 1])

with col_izq:
    try:
        st.image("logo_metrikm.png", use_container_width=True)
    except:
        st.info("🖼️ Metri KM")

with col_centro:
    st.title("Metri KM - TYM")
    st.markdown("### Plataforma de Inteligencia Deportiva y Adherencia al Plan")

with col_der:
    try:
        st.image("Tym Logo.jpg", use_container_width=True)
    except:
        st.info("🖼️ TYM")

# --- Panel Lateral (Sidebar) ---
with st.sidebar:
    # Logo superior en el menú de controles
    try:
        st.image("logo_metrikm.png", use_container_width=True)
    except:
        pass
        
    st.header("⚙️ 1. Entradas de Sistema")
    st.markdown("Carga los archivos obligatorios para iniciar el procesamiento.")

    st.markdown("**A. Maestro Histórico**")
    st.caption("Se lee y se guarda automáticamente en Google Drive — ya no hace falta subirlo a mano.")

    st.markdown("**B. Datos de Entrenamiento (Strava)**")
    fuente_datos_strava = st.radio(
        "Fuente de datos de Strava",
        ["📁 Excel manual (legado)", "🔄 Automático (API Strava)"],
        label_visibility="collapsed",
    )

    archivo_strava = None
    fecha_inicio_auto = None
    fecha_fin_auto = None

    if fuente_datos_strava == "📁 Excel manual (legado)":
        archivo_strava = st.file_uploader("Sube el Excel semanal de Strava", type=["xlsx", "xls"])
    else:
        import strava_sync
        lunes_defecto, domingo_defecto = strava_sync.semana_anterior()
        st.caption(f"Semana por defecto: {lunes_defecto.strftime('%d-%m-%Y')} al {domingo_defecto.strftime('%d-%m-%Y')} (lunes a domingo, la última semana ya cerrada).")
        with st.expander("📅 Elegir fechas manualmente (opcional)"):
            fecha_inicio_auto = st.date_input("Fecha inicio", value=lunes_defecto)
            fecha_fin_auto = st.date_input("Fecha fin", value=domingo_defecto)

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
# Esto es vital para que los tres botones de descarga no desaparezcan 
# de la pantalla al hacer clic en uno de ellos.
if 'diccionario_entregables' not in st.session_state:
    st.session_state['diccionario_entregables'] = None
if 'etiqueta_semana_actual' not in st.session_state:
    st.session_state['etiqueta_semana_actual'] = None

# -----------------------------------------------------------------------------
# 7.3: EJECUCIÓN PRINCIPAL (BOTÓN DE PROCESAMIENTO)
# -----------------------------------------------------------------------------
if st.button("🚀 PROCESAR EXCEL Y GENERAR ENTREGABLES", use_container_width=True):

    # Verificación de seguridad: en modo Excel manual, se necesita el archivo de Strava.
    # En modo automático, los datos se traen directo de la API, no hace falta el Excel.
    datos_strava_listos = archivo_strava is not None if fuente_datos_strava == "📁 Excel manual (legado)" else True

    if datos_strava_listos:

        with st.spinner("Purificando datos, calculando Adherencia TYM y generando gráficas..."):
            try:
                # --- FASE 1: EXTRACCIÓN (Sección 2) ---
                if fuente_datos_strava == "📁 Excel manual (legado)":
                    df_datos_reales = procesar_strava_excel(archivo_strava)
                else:
                    import strava_sync
                    df_datos_reales, errores_conexion = strava_sync.traer_datos_semana_automatico(fecha_inicio_auto, fecha_fin_auto)

                    if errores_conexion:
                        with st.expander(f"⚠️ {len(errores_conexion)} atleta(s) con problemas de conexión a Strava", expanded=True):
                            for nombre_atleta, mensaje_error in errores_conexion:
                                st.warning(f"**{nombre_atleta}**: {mensaje_error}")

                    if df_datos_reales.empty:
                        raise ValueError("No se pudo traer datos de ningún atleta conectado. Revisa la bóveda o las fechas elegidas.")

                    st.info(f"✅ Se trajeron datos automáticos de {len(df_datos_reales)} atleta(s) conectado(s), semana {fecha_inicio_auto.strftime('%d-%m-%Y')} al {fecha_fin_auto.strftime('%d-%m-%Y')}.")

                df_datos_plan = procesar_plan_individual(archivo_plan)
                
                # --- FASE 2: CÁLCULO DE KPI (Sección 4) ---
                df_calculado_kpi = calcular_kpis_tym(df_datos_reales, df_datos_plan, metas_globales_sidebar)
                
                # --- FASE 3: CONSOLA DE AUDITORÍA (DEBUG VISUAL) ---
                # Mostrar en pantalla los resultados antes de empaquetarlos para validar precisión
                with st.expander("🕵️‍♂️ CONSOLA DE AUDITORÍA (VERIFICAR ANTES DE DESCARGAR)", expanded=True):
                    st.markdown("**1. Lectura Pura de Strava (Mins Reales Extraídos):**")
                    st.dataframe(df_calculado_kpi[['Deportista', 'N_Mins_Real', 'B_Mins_Real', 'R_Mins_Real', 'T_Mins_Real']].head(10))
                    
                    st.markdown("**2. Cálculo de KPIs (Adherencia):**")
                    st.dataframe(df_calculado_kpi[['Deportista', 'TPI_Natacion', 'TPI_Ciclismo', 'TPI_Trote', 'TPI_Global', 'Es_Completo']].head(10))

                    if fuente_datos_strava != "📁 Excel manual (legado)":
                        st.markdown("**3. Datos nuevos traídos desde Strava (aún no se usan en el reporte, solo para verificar):**")
                        columnas_nuevas = [
                            'Deportista', 'N_Km_Real', 'B_Km_Real', 'R_Km_Real',
                            'B_Salida_Mas_Larga_Km', 'R_Salida_Mas_Larga_Km',
                            'B_Vel_Prom_Kmh', 'B_Vel_Max_Kmh', 'R_Vel_Prom_Kmh', 'R_Vel_Max_Kmh',
                            'B_Desnivel_M', 'R_Desnivel_M',
                            'Pulso_Promedio', 'Pulso_Maximo', 'Potencia_Promedio', 'Potencia_Maxima',
                        ]
                        st.dataframe(df_calculado_kpi[columnas_nuevas].head(10))

                # --- FASE 4: PERSISTENCIA DEL MAESTRO (Sección 5) ---
                import drive_storage
                with st.spinner("Descargando el Maestro Histórico desde Google Drive..."):
                    buffer_maestro_drive = drive_storage.descargar_maestro_desde_drive()
                diccionario_maestro_original = pd.read_excel(buffer_maestro_drive, sheet_name=None)

                etiqueta_semana_input = calcular_siguiente_etiqueta_semana(diccionario_maestro_original)
                st.session_state['etiqueta_semana_actual'] = etiqueta_semana_input
                st.info(f"🏷️ Etiqueta calculada automáticamente: **{etiqueta_semana_input}**")

                diccionario_maestro_actualizado = actualizar_maestro_tym(
                    diccionario_maestro_original,
                    df_calculado_kpi,
                    etiqueta_semana_input
                )

                # --- FASE 5: GENERACIÓN DE ENTREGABLES SEPARADOS (Sección 6) ---
                st.session_state['diccionario_entregables'] = generar_entregables_separados(
                    df_calculado_kpi,
                    diccionario_maestro_actualizado,
                    etiqueta_semana_input
                )

                # --- FASE 6: GUARDADO DEL MAESTRO ACTUALIZADO EN GOOGLE DRIVE ---
                with st.spinner("Guardando el Maestro actualizado en Google Drive..."):
                    drive_storage.subir_maestro_a_drive(st.session_state['diccionario_entregables']['excel_maestro'])

                st.success("✅ ¡Procesamiento completado con éxito! El Maestro quedó guardado en Drive. Revisa la consola y descarga tus archivos.")

            except Exception as error_critico:
                st.error(f"❌ Error crítico durante el procesamiento: {str(error_critico)}")
    else:
        st.warning("⚠️ Debes cargar el Excel semanal de Strava en el panel lateral para iniciar.")

# -----------------------------------------------------------------------------
# 7.4: DESPLIEGUE DE LOS TRES BOTONES DE DESCARGA INDEPENDIENTES
# -----------------------------------------------------------------------------
if st.session_state['diccionario_entregables'] is not None:
    st.markdown("### 📥 Descarga de Archivos Procesados")
    st.markdown("Selecciona el entregable que deseas descargar:")
    
    columna_excel, columna_word, columna_zip = st.columns(3)
    
    with columna_excel:
        st.download_button(
            label="📊 1. Descargar Maestro Actualizado (.xlsx)",
            data=st.session_state['diccionario_entregables']['excel_maestro'],
            file_name=f"01_Estadisticas_TYM_{st.session_state['etiqueta_semana_actual']}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        
    with columna_word:
        st.download_button(
            label="📄 2. Descargar Reporte Grupal (.docx)",
            data=st.session_state['diccionario_entregables']['word_grupal'],
            file_name=f"02_Reporte_General_{st.session_state['etiqueta_semana_actual']}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
        
    with columna_zip:
        st.download_button(
            label="🗂️ 3. Descargar Fichas Individuales (.zip)",
            data=st.session_state['diccionario_entregables']['zip_fichas'],
            file_name=f"03_Fichas_Individuales_{st.session_state['etiqueta_semana_actual']}.zip",
            mime="application/zip",
            use_container_width=True
        )
