"""
Cálculo de la semana a procesar y manejo de sus etiquetas ("Sem 50").

Regla del club: siempre se procesa la SEMANA VENCIDA, es decir, la semana
calendario completa (lunes a domingo, hora de Chile) anterior a la semana
en curso. El número es la semana ISO de ese lunes, así que no depende de
cuántas veces se haya apretado "Procesar".

Etiquetas:
- Semanas del año base (2026): "Sem 50" (formato histórico del Maestro).
- Semanas de otros años: "Sem 01-2027". Así el cambio de año no choca
  con las semanas ya guardadas.

Este módulo no depende de Streamlit, para poder probarlo por separado.
"""
import re
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

TZ_CHILE = ZoneInfo("America/Santiago")

# Año al que pertenecen las etiquetas antiguas sin año ("Sem 50").
ANIO_BASE = 2026

_PATRON_ETIQUETA = re.compile(r'^\s*SEM\s*(\d{1,2})(?:\s*-\s*(\d{4}))?\s*$', re.IGNORECASE)


def etiqueta_semana(anio, numero):
    """(2026, 50) -> 'Sem 50'; (2027, 1) -> 'Sem 01-2027'."""
    if anio == ANIO_BASE:
        return f"Sem {numero:02d}"
    return f"Sem {numero:02d}-{anio}"


def parsear_etiqueta(texto):
    """'Sem 50' -> (2026, 50); 'Sem 01-2027' -> (2027, 1); otro texto -> None."""
    coincidencia = _PATRON_ETIQUETA.match(str(texto))
    if not coincidencia:
        return None
    numero = int(coincidencia.group(1))
    anio = int(coincidencia.group(2)) if coincidencia.group(2) else ANIO_BASE
    return anio, numero


def es_columna_semana(nombre):
    """True solo para nombres tipo 'Sem 50' o 'Sem 01-2027' (no 'Semana_Record')."""
    return parsear_etiqueta(nombre) is not None


def clave_orden(nombre):
    """Clave para ordenar etiquetas cronológicamente (año, número)."""
    datos = parsear_etiqueta(nombre)
    return datos if datos is not None else (0, 0)


def semana_vencida(ahora=None):
    """
    Devuelve los datos de la semana completa anterior a la actual:
    {'lunes', 'domingo', 'anio', 'numero', 'etiqueta'}.
    """
    if ahora is None:
        ahora = datetime.now(TZ_CHILE)
    lunes_actual = ahora.date() - timedelta(days=ahora.weekday())
    lunes = lunes_actual - timedelta(days=7)
    domingo = lunes_actual - timedelta(days=1)
    anio_iso, numero_iso, _ = lunes.isocalendar()
    return {
        'lunes': lunes,
        'domingo': domingo,
        'anio': anio_iso,
        'numero': numero_iso,
        'etiqueta': etiqueta_semana(anio_iso, numero_iso),
    }


def texto_rango(info_semana):
    """'08-12-2026 al 14-12-2026'"""
    return f"{info_semana['lunes'].strftime('%d-%m-%Y')} al {info_semana['domingo'].strftime('%d-%m-%Y')}"
