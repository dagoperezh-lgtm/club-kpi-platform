"""
Página de PRUEBA (Fase 1): trae actividades reales desde Strava para un
atleta ya conectado en la bóveda, usando el refresco automático de token,
y muestra el resumen agrupado por disciplina.

Esto no toca el reporte real (app.py) todavía — es solo para validar que
la lectura automática funciona antes de conectarla al flujo completo.
"""
import streamlit as st
from datetime import datetime, timedelta, timezone

import strava_sync as sync

st.set_page_config(page_title="Prueba Lectura Strava - Metri KM", page_icon="🧪", layout="centered")
st.title("🧪 Prueba: Lectura Automática desde Strava")
st.caption("Fase 1 — no modifica el reporte real, solo valida la conexión.")

boveda, hoja = sync.leer_atletas_boveda()

if not boveda:
    st.warning("No hay atletas conectados en la bóveda todavía. Conéctate primero desde el Portal de Sincronización.")
else:
    atleta = st.selectbox("Elige un atleta ya conectado", sorted(boveda.keys()))
    dias = st.number_input("Días hacia atrás a consultar", min_value=1, max_value=90, value=7)

    if st.button("🔄 Traer mis datos de Strava"):
        with st.spinner("Refrescando token y consultando la API de Strava..."):
            try:
                access_token = sync.refrescar_token_si_necesario(atleta, boveda[atleta], hoja)

                fin = datetime.now(timezone.utc)
                inicio = fin - timedelta(days=int(dias))
                actividades = sync.obtener_actividades_periodo(access_token, inicio, fin)

                st.success(f"Se encontraron {len(actividades)} actividades en los últimos {dias} días.")

                resumen = sync.procesar_actividades(actividades)

                st.subheader("Resumen por disciplina")
                for disciplina in sync.DISCIPLINAS:
                    d = resumen[disciplina]
                    if d["num_actividades"] == 0:
                        continue
                    with st.expander(f"{disciplina} — {d['num_actividades']} actividad(es)", expanded=True):
                        col1, col2, col3 = st.columns(3)
                        col1.metric("Tiempo total", f"{d['tiempo_min']} min")
                        col2.metric("Distancia acumulada", f"{d['distancia_km']} km")
                        col3.metric("Salida más larga", f"{d['salida_mas_larga_km']} km")
                        col1.metric("Velocidad promedio", f"{d['velocidad_promedio_kmh']} km/h")
                        col2.metric("Velocidad máxima", f"{d['velocidad_maxima_kmh']} km/h")
                        col3.metric("Desnivel acumulado", f"{d['desnivel_m']} m")

                st.subheader("Datos personales (no comparables)")
                col1, col2 = st.columns(2)
                col1.metric("Pulso promedio", f"{resumen['pulso_promedio']} ppm" if resumen["pulso_promedio"] else "Sin datos")
                col1.metric("Pulso máximo", f"{resumen['pulso_maximo']} ppm" if resumen["pulso_maximo"] else "Sin datos")
                col2.metric("Potencia promedio", f"{resumen['potencia_promedio']} W" if resumen["potencia_promedio"] else "Sin datos")
                col2.metric("Potencia máxima", f"{resumen['potencia_maxima']} W" if resumen["potencia_maxima"] else "Sin datos")

                with st.expander("🕵️ Ver datos crudos de la API (debug)"):
                    st.json(actividades)

            except Exception as error:
                st.error(f"❌ Error durante la prueba: {error}")
