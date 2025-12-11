# =============================================================================
# APLICACIÓN STREAMLIT: GENERADOR DE PROPUESTAS DE RECURSOS HIDRICOS
# =============================================================================
# 
# DESCRIPCIÓN: Esta aplicación genera propuestas automáticas para estudios
# de recurso hídrico, calculando horas estimadas y costos para diferentes
# especialistas (Especialista, Jefe, Gerente).
#
# ESTRUCTURA:
# 1. IMPORTS Y CONFIGURACIÓN
# 2. FUNCIONES AUXILIARES
# 3. FUNCIONES DE CÁLCULO
# 4. FUNCIONES DE INTERFAZ
# 5. FUNCIÓN PRINCIPAL
# 6. GENERACIÓN DE DOCUMENTOS
# =============================================================================

# =============================================================================
# 1. IMPORTS Y CONFIGURACIÓN
# =============================================================================
import streamlit as st
import pandas as pd
from datetime import date
from docx import Document
import tempfile
import os
from pathlib import Path
import matplotlib.pyplot as plt
import math
import plotly.express as px
from openpyxl import load_workbook
import io

# =============================================================================
# 2. CONFIGURACIÓN DE RUTAS Y CONSTANTES
# =============================================================================
# Obtener el directorio base del proyecto (donde está propuestas.py)
BASE_DIR = Path(__file__).resolve().parent
RUTA_COMUNAS = BASE_DIR / "input" / "IDComunas.csv"
RUTA_PLANTILLA = BASE_DIR / "input" / "PPT_Tipo_RecursoHidrico.docx"
RUTA_PLANTILLA_2 = BASE_DIR / "input" / "PPT_Tipo_RecursoHidrico.xlsx"

# Constantes de tarifas planas
TARIFA_PLANA_INFORME_RECURSO_HIDRICO = 60
HORAS_POR_REUNION_ESPECIALISTA = 2
HORAS_POR_REUNION_JEFE = 1
HORAS_POR_REUNION_GERENTE = 0.5
HORAS_POR_DIA_TERRENO = 10
HORAS_POR_ADENDA_ESPECIALISTA = 20

# Porcentajes de participación por estamento
PORCENTAJE_JEFE_ESPECIALISTA = 0.1
PORCENTAJE_GERENTE_ESPECIALISTA = 0.01

# Constantes de costos unitarios para actividades de terreno - Recurso Hídrico
COSTO_UNITARIO_ACREDITACION_E = 1
COSTO_UNITARIO_ACREDITACION_JE = 1
COSTO_UNITARIO_ACREDITACION_GE = 1

COSTO_UNITARIO_MUESTRAS_E = 2
COSTO_UNITARIO_MUESTRAS_JE = 1
COSTO_UNITARIO_MUESTRAS_GE = 0

COSTO_UNITARIO_POZOMETRO_E = 3
COSTO_UNITARIO_POZOMETRO_JE = 1
COSTO_UNITARIO_POZOMETRO_GE = 0

# Constantes de costos unitarios para otros servicios - Recurso Hídrico
COSTO_UNITARIO_REVISION_NUMERICO_E = 15
COSTO_UNITARIO_REVISION_NUMERICO_JE = 30
COSTO_UNITARIO_REVISION_NUMERICO_GE = 0.01

COSTO_UNITARIO_REVISION_CONCEPTUAL_E = 20
COSTO_UNITARIO_REVISION_CONCEPTUAL_JE = 40
COSTO_UNITARIO_REVISION_CONCEPTUAL_GE = 0.01

COSTO_UNITARIO_PAT_BARRERA_E = 10
COSTO_UNITARIO_PAT_BARRERA_JE = 20
COSTO_UNITARIO_PAT_BARRERA_GE = 0.01

COSTO_UNITARIO_DESARROLLO_CONCEPTUAL_E = 100
COSTO_UNITARIO_DESARROLLO_CONCEPTUAL_JE = 40
COSTO_UNITARIO_DESARROLLO_CONCEPTUAL_GE = 0.01

# Constantes de costos unitarios para servicios de glaciares
COSTO_UNITARIO_DELIMITACION_AI_E = 5
COSTO_UNITARIO_DELIMITACION_AI_JE = 0.05
COSTO_UNITARIO_DELIMITACION_AI_GE = 0.01

COSTO_UNITARIO_GENERACION_INFO_E = 16
COSTO_UNITARIO_GENERACION_INFO_JE = 0.05
COSTO_UNITARIO_GENERACION_INFO_GE = 0

COSTO_UNITARIO_REVISION_INVENTARIOS_E = 8
COSTO_UNITARIO_REVISION_INVENTARIOS_JE = 0.05
COSTO_UNITARIO_REVISION_INVENTARIOS_GE = 0

COSTO_UNITARIO_ANALISIS_ECC_E = 5
COSTO_UNITARIO_ANALISIS_ECC_JE = 0.05
COSTO_UNITARIO_ANALISIS_ECC_GE = 0.01

# Constantes de costos unitarios para servicios de calidad de aguas
COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_E = 5
COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_JE = 0.5
COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_GE = 0.01

COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_E = 2
COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_JE = 0.01
COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_GE = 0

COSTO_UNITARIO_CALIDAD_CARACTERIZACION_E = 24
COSTO_UNITARIO_CALIDAD_CARACTERIZACION_JE = 0.02
COSTO_UNITARIO_CALIDAD_CARACTERIZACION_GE = 0

COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_E = 5
COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_JE = 0.02
COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_GE = 0.01

# Constantes de costos unitarios para servicios de hidrogeología
COSTO_UNITARIO_HIDRO_DELIMITACION_AI_E = 5
COSTO_UNITARIO_HIDRO_DELIMITACION_AI_JE = 0.5
COSTO_UNITARIO_HIDRO_DELIMITACION_AI_GE = 0.05

COSTO_UNITARIO_HIDRO_ANALISIS_E = 9
COSTO_UNITARIO_HIDRO_ANALISIS_JE = 0.02
COSTO_UNITARIO_HIDRO_ANALISIS_GE = 0

COSTO_UNITARIO_HIDRO_CARACTERIZACION_E = 9
COSTO_UNITARIO_HIDRO_CARACTERIZACION_JE = 0.02
COSTO_UNITARIO_HIDRO_CARACTERIZACION_GE = 0

COSTO_UNITARIO_HIDRO_PARAMETROS_E = 18
COSTO_UNITARIO_HIDRO_PARAMETROS_JE = 0.02
COSTO_UNITARIO_HIDRO_PARAMETROS_GE = 0

COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_E = 9
COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_JE = 0.02
COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_GE = 0

COSTO_UNITARIO_HIDRO_INTERACCION_E = 9
COSTO_UNITARIO_HIDRO_INTERACCION_JE = 0.02
COSTO_UNITARIO_HIDRO_INTERACCION_GE = 0

COSTO_UNITARIO_HIDRO_GEOLOGIA_E = 9
COSTO_UNITARIO_HIDRO_GEOLOGIA_JE = 0.02
COSTO_UNITARIO_HIDRO_GEOLOGIA_GE = 0

COSTO_UNITARIO_HIDRO_MAPAS_E = 9
COSTO_UNITARIO_HIDRO_MAPAS_JE = 0.02
COSTO_UNITARIO_HIDRO_MAPAS_GE = 0

COSTO_UNITARIO_HIDRO_ECC_E = 9
COSTO_UNITARIO_HIDRO_ECC_JE = 0.5
COSTO_UNITARIO_HIDRO_ECC_GE = 0.01

# Constantes de costos unitarios para servicios de hidrología
COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_E = 5
COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_JE = 0.5
COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_GE = 0.01

COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_E = 24
COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_GE = 0

COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_E = 9
COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_GE = 0

COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_E = 5
COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_GE = 0

COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_E = 5
COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_GE = 0

COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_E = 5
COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_GE = 0

COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_E = 5
COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_GE = 0

COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_E = 9
COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_GE = 0

COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_E = 40
COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_GE = 0

COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_E = 40
COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_JE = 0.02
COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_GE = 0

COSTO_UNITARIO_HIDROLOGIA_ECC_E = 9
COSTO_UNITARIO_HIDROLOGIA_ECC_JE = 0.5
COSTO_UNITARIO_HIDROLOGIA_ECC_GE = 0.01

# =============================================================================
# 3. FUNCIONES AUXILIARES
# =============================================================================

def cargar_datos_comunas():
    """Carga los datos de comunas y regiones desde el archivo CSV."""
    try:
        df = pd.read_csv(str(RUTA_COMUNAS), encoding='ISO-8859-1', sep=';')
        return df, sorted(df["Región"].unique())
    except FileNotFoundError:
        st.error(f"❌ No se encontró el archivo de comunas en: {RUTA_COMUNAS}")
        return pd.DataFrame(), []

def calcular_horas_por_estamento(horas_especialista, porcentaje_jefe=None, porcentaje_gerente=None):
    """
    Calcula las horas para jefe y gerente basado en las horas del especialista.
    
    Args:
        horas_especialista: Horas del especialista
        porcentaje_jefe: Porcentaje para jefe (default: PORCENTAJE_JEFE_ESPECIALISTA)
        porcentaje_gerente: Porcentaje para gerente (default: PORCENTAJE_GERENTE_ESPECIALISTA)
    
    Returns:
        tuple: (horas_jefe, horas_gerente)
    """
    if porcentaje_jefe is None:
        porcentaje_jefe = PORCENTAJE_JEFE_ESPECIALISTA
    if porcentaje_gerente is None:
        porcentaje_gerente = PORCENTAJE_GERENTE_ESPECIALISTA
    
    horas_jefe = math.ceil(horas_especialista * porcentaje_jefe)
    horas_gerente = math.ceil(horas_especialista * porcentaje_gerente)
    
    return horas_jefe, horas_gerente

def calcular_costos(total_eh, total_jeh, total_geh, br_e, br_je, br_ge, utilidad_pct):
    """
    Calcula los costos totales con y sin utilidad.
    
    Returns:
        tuple: (sin_utilidad, total_final)
    """
    sin_utilidad = (total_eh * br_e) + (total_jeh * br_je) + (total_geh * br_ge)
    total_final = math.ceil(sin_utilidad * (1 + utilidad_pct / 100))
    return sin_utilidad, total_final

# === Función para reemplazar campos en Excel ===
    wb = load_workbook(ruta_entrada)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    texto_modificado = cell.value
                    for key, val in reemplazos.items():
                        marcador = f"{{{{{key}}}}}"
                        texto_modificado = texto_modificado.replace(marcador, str(val))
                    if texto_modificado != cell.value:
                        # Intentar convertir a número si es posible
                        try:
                            # Si la celda es solo un número, convertir a int o float
                            texto_strip = texto_modificado.strip()
                            if texto_strip.replace('.', '', 1).isdigit() and texto_strip.count('.') < 2:
                                if '.' in texto_strip:
                                    cell.value = float(texto_strip)
                                else:
                                    cell.value = int(texto_strip)
                            else:
                                cell.value = texto_modificado
                        except:
                            cell.value = texto_modificado
    wb.save(ruta_salida)

# =============================================================================
# 4. CARGA DE DATOS BÁSICOS
# =============================================================================
comunas_df, regiones = cargar_datos_comunas()

# =============================================================================
# 5. FUNCIONES DE INTERFAZ
# =============================================================================

def interfaz_informacion_general(comunas_df, regiones):
    """Interfaz para la información general del proyecto."""
    with st.expander("🔎 Información General", expanded=False):
        # --- Datos del proyecto ---
        col1, col2 = st.columns(2)
        with col1:
            codigo = st.text_input("Código de proyecto", placeholder="MY-XXX-2025")
            fecha = st.date_input("Fecha", value=date.today())
        with col2:
            cliente = st.text_input("Cliente", value="Cliente")
            estudio = st.selectbox("Tipo de estudio", ["DIA", "EIA", "API", "Asesoría", "Adenda"])

        # --- Nombre y versión del estudio ---
        col_nombre, col_version = st.columns([3, 1])
        with col_nombre:
            nombre = st.text_input("Nombre del estudio", placeholder="Amplicación rajo sur")
        with col_version:
            version = st.selectbox("Revisión", ["RevA", "RevB", "Rev0"])

        # --- Ubicación del proyecto ---
        col3, col4 = st.columns(2)
        with col3:
            region = st.selectbox("Región", regiones)
        with col4:
            comunas_region = comunas_df[comunas_df["Región"] == region]["Comuna"].tolist()
            comuna = st.selectbox("Comuna", comunas_region)
    
        descripcion = st.text_area("Descripción breve del proyecto", height=100, placeholder="Ej: El proyecto consiste en la expanción del rajo...")

        objetivos = st.text_area(
        "Objetivos específicos del proyecto (eliminar los que no correspondan)",
        height=250,
        value=
        "En este documento se realizará lo siguiente:\n"
        " -Hidrología: caracterización, definición de área de influencia y evaluación de impacto.\n"
        " -Hidrogeología: caracterización, definición de área de influencia y evaluación de impacto.\n"
        " -Calidad del agua: caracterización, definición de área de influencia y evaluación de impacto.\n"
        " -Glaciares: caracterización, definición de área de influencia y evaluación de impacto.\n"
        "Se considera también:\n"
        " -Revisión de modelo numérico.\n"
        " -Revisión de modelo conceptual.\n"
        " -Desarrollo de modelo conceptual.\n"
        " -Revisión de plan de alerta temprana (PAT) y/o medidas de prevención y mitigación.")

    return {
        'codigo': codigo,
        'fecha': fecha,
        'cliente': cliente,
        'estudio': estudio,
        'nombre': nombre,
        'version': version,
        'region': region,
        'comuna': comuna,
        'descripcion': descripcion,
        'objetivos': objetivos        
    }

def interfaz_Hidrología():
    """Interfaz para informe hidrología."""
    with st.expander("🌊 Hidrología", expanded=False):
        col1 = st.columns([1])
        
        with col1[0]:
            # --- 1. Delimitación y justificación AI ---
            incluye_hidrologia_delimitacion_ai = st.radio("**1. Delimitación y justificación AI**", options=["Sí", "No"], index=0, key="hidrologia_delimitacion_radio")
            if incluye_hidrologia_delimitacion_ai == "Sí":
                horas_hidrologia_delimitacion_ai_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_E)
                horas_hidrologia_delimitacion_ai_je = math.ceil(horas_hidrologia_delimitacion_ai_e * COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_JE)
                horas_hidrologia_delimitacion_ai_ge = math.ceil(horas_hidrologia_delimitacion_ai_e * COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_GE)
            else:
                horas_hidrologia_delimitacion_ai_e = 0
                horas_hidrologia_delimitacion_ai_je = 0
                horas_hidrologia_delimitacion_ai_ge = 0

            # --- 2. Definición y análisis de morfometría de cuencas ---
            incluye_hidrologia_morfometria = st.radio("**2. Definición y análisis de morfometría de cuencas**", options=["Sí", "No"], index=0, key="hidrologia_morfometria_radio")
            if incluye_hidrologia_morfometria == "Sí":
                horas_hidrologia_morfometria_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_E)
                horas_hidrologia_morfometria_je = math.ceil(horas_hidrologia_morfometria_e * COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_JE)
                horas_hidrologia_morfometria_ge = math.ceil(horas_hidrologia_morfometria_e * COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_GE)
            else:
                horas_hidrologia_morfometria_e = 0
                horas_hidrologia_morfometria_je = 0
                horas_hidrologia_morfometria_ge = 0

            # --- 3. Determinación y análisis de red hídrica ---
            incluye_hidrologia_red_hidrica = st.radio("**3. Determinación y análisis de red hídrica**", options=["Sí", "No"], index=0, key="hidrologia_red_radio")
            if incluye_hidrologia_red_hidrica == "Sí":
                horas_hidrologia_red_hidrica_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_E)
                horas_hidrologia_red_hidrica_je = math.ceil(horas_hidrologia_red_hidrica_e * COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_JE)
                horas_hidrologia_red_hidrica_ge = math.ceil(horas_hidrologia_red_hidrica_e * COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_GE)
            else:
                horas_hidrologia_red_hidrica_e = 0
                horas_hidrologia_red_hidrica_je = 0
                horas_hidrologia_red_hidrica_ge = 0

            # --- 4. Análisis de precipitaciones ---
            col_prec1, col_prec2 = st.columns([2, 1])
            with col_prec1:
                incluye_hidrologia_precipitaciones = st.radio("**4. Análisis de precipitaciones**", options=["Sí", "No"], index=0, key="hidrologia_precipitaciones_radio")
            with col_prec2:
                num_estaciones_precipitaciones = st.number_input("N° estaciones", min_value=0, step=1, value=1, key="num_estaciones_precipitaciones")
            if incluye_hidrologia_precipitaciones == "Sí":
                horas_hidrologia_precipitaciones_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_E * num_estaciones_precipitaciones)
                horas_hidrologia_precipitaciones_je = math.ceil(horas_hidrologia_precipitaciones_e * COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_JE)
                horas_hidrologia_precipitaciones_ge = math.ceil(horas_hidrologia_precipitaciones_e * COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_GE)
            else:
                horas_hidrologia_precipitaciones_e = 0
                horas_hidrologia_precipitaciones_je = 0
                horas_hidrologia_precipitaciones_ge = 0

            # --- 5. Análisis de fluviometría ---
            col_fluv1, col_fluv2 = st.columns([2, 1])
            with col_fluv1:
                incluye_hidrologia_fluviometria = st.radio("**5. Análisis de fluviometría**", options=["Sí", "No"], index=0, key="hidrologia_fluviometria_radio")
            with col_fluv2:
                num_estaciones_fluviometria = st.number_input("N° estaciones", min_value=0, step=1, value=1, key="num_estaciones_fluviometria")
            if incluye_hidrologia_fluviometria == "Sí":
                horas_hidrologia_fluviometria_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_E * num_estaciones_fluviometria)
                horas_hidrologia_fluviometria_je = math.ceil(horas_hidrologia_fluviometria_e * COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_JE)
                horas_hidrologia_fluviometria_ge = math.ceil(horas_hidrologia_fluviometria_e * COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_GE)
            else:
                horas_hidrologia_fluviometria_e = 0
                horas_hidrologia_fluviometria_je = 0
                horas_hidrologia_fluviometria_ge = 0

            # --- 6. Análisis de temperatura ---
            col_temp1, col_temp2 = st.columns([2, 1])
            with col_temp1:
                incluye_hidrologia_temperatura = st.radio("**6. Análisis de temperatura**", options=["Sí", "No"], index=0, key="hidrologia_temperatura_radio")
            with col_temp2:
                num_estaciones_temperatura = st.number_input("N° estaciones", min_value=0, step=1, value=1, key="num_estaciones_temperatura")
            if incluye_hidrologia_temperatura == "Sí":
                horas_hidrologia_temperatura_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_E * num_estaciones_temperatura)
                horas_hidrologia_temperatura_je = math.ceil(horas_hidrologia_temperatura_e * COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_JE)
                horas_hidrologia_temperatura_ge = math.ceil(horas_hidrologia_temperatura_e * COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_GE)
            else:
                horas_hidrologia_temperatura_e = 0
                horas_hidrologia_temperatura_je = 0
                horas_hidrologia_temperatura_ge = 0

            # --- 7. Análisis de evapotranspiración ---
            col_evap1, col_evap2 = st.columns([2, 1])
            with col_evap1:
                incluye_hidrologia_evapotranspiracion = st.radio("**7. Análisis de evapotranspiración**", options=["Sí", "No"], index=0, key="hidrologia_evapotranspiracion_radio")
            with col_evap2:
                num_estaciones_evapotranspiracion = st.number_input("N° estaciones", min_value=0, step=1, value=1, key="num_estaciones_evapotranspiracion")
            if incluye_hidrologia_evapotranspiracion == "Sí":
                horas_hidrologia_evapotranspiracion_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_E * num_estaciones_evapotranspiracion)
                horas_hidrologia_evapotranspiracion_je = math.ceil(horas_hidrologia_evapotranspiracion_e * COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_JE)
                horas_hidrologia_evapotranspiracion_ge = math.ceil(horas_hidrologia_evapotranspiracion_e * COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_GE)
            else:
                horas_hidrologia_evapotranspiracion_e = 0
                horas_hidrologia_evapotranspiracion_je = 0
                horas_hidrologia_evapotranspiracion_ge = 0

            # --- 8. Análisis de cambio climático ---
            incluye_hidrologia_cambio_climatico = st.radio("**8. Análisis de cambio climático**", options=["Sí", "No"], index=0, key="hidrologia_cambio_climatico_radio")
            if incluye_hidrologia_cambio_climatico == "Sí":
                horas_hidrologia_cambio_climatico_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_E)
                horas_hidrologia_cambio_climatico_je = math.ceil(horas_hidrologia_cambio_climatico_e * COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_JE)
                horas_hidrologia_cambio_climatico_ge = math.ceil(horas_hidrologia_cambio_climatico_e * COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_GE)
            else:
                horas_hidrologia_cambio_climatico_e = 0
                horas_hidrologia_cambio_climatico_je = 0
                horas_hidrologia_cambio_climatico_ge = 0

            # --- 9. Estudio de crecidas ---
            col_crec1, col_crec2 = st.columns([2, 1])
            with col_crec1:
                incluye_hidrologia_crecidas = st.radio("**9. Estudio de crecidas**", options=["Sí", "No"], index=1, key="hidrologia_crecidas_radio")
            with col_crec2:
                num_cauces_crecidas = st.number_input("N° cauces", min_value=0, step=1, value=1, key="num_cauces_crecidas")
            if incluye_hidrologia_crecidas == "Sí":
                horas_hidrologia_crecidas_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_E * num_cauces_crecidas)
                horas_hidrologia_crecidas_je = math.ceil(horas_hidrologia_crecidas_e * COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_JE)
                horas_hidrologia_crecidas_ge = math.ceil(horas_hidrologia_crecidas_e * COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_GE)
            else:
                horas_hidrologia_crecidas_e = 0
                horas_hidrologia_crecidas_je = 0
                horas_hidrologia_crecidas_ge = 0

            # --- 10. Modelación Hec-Ras ---
            col_hec1, col_hec2 = st.columns([2, 1])
            with col_hec1:
                incluye_hidrologia_modelacion_hecras = st.radio("**10. Modelación Hec-Ras**", options=["Sí", "No"], index=1, key="hidrologia_hecras_radio")
            with col_hec2:
                num_cauces_hecras = st.number_input("N° cauces", min_value=0, step=1, value=1, key="num_cauces_hecras")
            if incluye_hidrologia_modelacion_hecras == "Sí":
                horas_hidrologia_hecras_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_E * num_cauces_hecras)
                horas_hidrologia_hecras_je = math.ceil(horas_hidrologia_hecras_e * COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_JE)
                horas_hidrologia_hecras_ge = math.ceil(horas_hidrologia_hecras_e * COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_GE)
            else:
                horas_hidrologia_hecras_e = 0
                horas_hidrologia_hecras_je = 0
                horas_hidrologia_hecras_ge = 0

            # --- 11. Análisis ECC Art. 11 RSEIA ---
            incluye_hidrologia_ecc = st.radio("**11. Análisis ECC Art. 11 RSEIA**", options=["Sí", "No"], index=0, key="hidrologia_ecc_radio")
            if incluye_hidrologia_ecc == "Sí":
                horas_hidrologia_ecc_e = math.ceil(COSTO_UNITARIO_HIDROLOGIA_ECC_E)
                horas_hidrologia_ecc_je = math.ceil(horas_hidrologia_ecc_e * COSTO_UNITARIO_HIDROLOGIA_ECC_JE)
                horas_hidrologia_ecc_ge = math.ceil(horas_hidrologia_ecc_e * COSTO_UNITARIO_HIDROLOGIA_ECC_GE)
            else:
                horas_hidrologia_ecc_e = 0
                horas_hidrologia_ecc_je = 0
                horas_hidrologia_ecc_ge = 0

            # --- FACTOR DE COMPLEJIDAD GENERAL ---
            st.markdown("---")
            factor_complejidad_hidrologia = st.number_input("**Factor de complejidad general para hidrología**", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="factor_complejidad_hidrologia_general")
            
            # Aplicar el factor de complejidad general a todas las horas
            horas_hidrologia_delimitacion_ai_e = math.ceil(horas_hidrologia_delimitacion_ai_e * factor_complejidad_hidrologia)
            horas_hidrologia_delimitacion_ai_je = math.ceil(horas_hidrologia_delimitacion_ai_e * COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_JE)
            horas_hidrologia_delimitacion_ai_ge = math.ceil(horas_hidrologia_delimitacion_ai_e * COSTO_UNITARIO_HIDROLOGIA_DELIMITACION_AI_GE)
            
            horas_hidrologia_morfometria_e = math.ceil(horas_hidrologia_morfometria_e * factor_complejidad_hidrologia)
            horas_hidrologia_morfometria_je = math.ceil(horas_hidrologia_morfometria_e * COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_JE)
            horas_hidrologia_morfometria_ge = math.ceil(horas_hidrologia_morfometria_e * COSTO_UNITARIO_HIDROLOGIA_MORFOMETRIA_GE)
            
            horas_hidrologia_red_hidrica_e = math.ceil(horas_hidrologia_red_hidrica_e * factor_complejidad_hidrologia)
            horas_hidrologia_red_hidrica_je = math.ceil(horas_hidrologia_red_hidrica_e * COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_JE)
            horas_hidrologia_red_hidrica_ge = math.ceil(horas_hidrologia_red_hidrica_e * COSTO_UNITARIO_HIDROLOGIA_RED_HIDRICA_GE)
            
            horas_hidrologia_precipitaciones_e = math.ceil(horas_hidrologia_precipitaciones_e * factor_complejidad_hidrologia)
            horas_hidrologia_precipitaciones_je = math.ceil(horas_hidrologia_precipitaciones_e * COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_JE)
            horas_hidrologia_precipitaciones_ge = math.ceil(horas_hidrologia_precipitaciones_e * COSTO_UNITARIO_HIDROLOGIA_PRECIPITACIONES_GE)
            
            horas_hidrologia_fluviometria_e = math.ceil(horas_hidrologia_fluviometria_e * factor_complejidad_hidrologia)
            horas_hidrologia_fluviometria_je = math.ceil(horas_hidrologia_fluviometria_e * COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_JE)
            horas_hidrologia_fluviometria_ge = math.ceil(horas_hidrologia_fluviometria_e * COSTO_UNITARIO_HIDROLOGIA_FLUVIOMETRIA_GE)
            
            horas_hidrologia_temperatura_e = math.ceil(horas_hidrologia_temperatura_e * factor_complejidad_hidrologia)
            horas_hidrologia_temperatura_je = math.ceil(horas_hidrologia_temperatura_e * COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_JE)
            horas_hidrologia_temperatura_ge = math.ceil(horas_hidrologia_temperatura_e * COSTO_UNITARIO_HIDROLOGIA_TEMPERATURA_GE)
            
            horas_hidrologia_evapotranspiracion_e = math.ceil(horas_hidrologia_evapotranspiracion_e * factor_complejidad_hidrologia)
            horas_hidrologia_evapotranspiracion_je = math.ceil(horas_hidrologia_evapotranspiracion_e * COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_JE)
            horas_hidrologia_evapotranspiracion_ge = math.ceil(horas_hidrologia_evapotranspiracion_e * COSTO_UNITARIO_HIDROLOGIA_EVAPOTRANSPIRACION_GE)
            
            horas_hidrologia_cambio_climatico_e = math.ceil(horas_hidrologia_cambio_climatico_e * factor_complejidad_hidrologia)
            horas_hidrologia_cambio_climatico_je = math.ceil(horas_hidrologia_cambio_climatico_e * COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_JE)
            horas_hidrologia_cambio_climatico_ge = math.ceil(horas_hidrologia_cambio_climatico_e * COSTO_UNITARIO_HIDROLOGIA_CAMBIO_CLIMATICO_GE)
            
            horas_hidrologia_crecidas_e = math.ceil(horas_hidrologia_crecidas_e * factor_complejidad_hidrologia)
            horas_hidrologia_crecidas_je = math.ceil(horas_hidrologia_crecidas_e * COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_JE)
            horas_hidrologia_crecidas_ge = math.ceil(horas_hidrologia_crecidas_e * COSTO_UNITARIO_HIDROLOGIA_CRECIDAS_GE)
            
            horas_hidrologia_hecras_e = math.ceil(horas_hidrologia_hecras_e * factor_complejidad_hidrologia)
            horas_hidrologia_hecras_je = math.ceil(horas_hidrologia_hecras_e * COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_JE)
            horas_hidrologia_hecras_ge = math.ceil(horas_hidrologia_hecras_e * COSTO_UNITARIO_HIDROLOGIA_MODELACION_HECRAS_GE)
            
            horas_hidrologia_ecc_e = math.ceil(horas_hidrologia_ecc_e * factor_complejidad_hidrologia)
            horas_hidrologia_ecc_je = math.ceil(horas_hidrologia_ecc_e * COSTO_UNITARIO_HIDROLOGIA_ECC_JE)
            horas_hidrologia_ecc_ge = math.ceil(horas_hidrologia_ecc_e * COSTO_UNITARIO_HIDROLOGIA_ECC_GE)

        # --- SECCIÓN DE HORAS ESTIMADAS Y TOTALES ---

        st.markdown("**Horas estimadas - Hidrología**")
        
        # Crear DataFrame para mostrar las horas de manera organizada
        datos_hidrologia_tabla = {
            'Servicio': [
                'Delimitación y justificación AI',
                'Definición y análisis de morfometría de cuencas',
                'Determinación y análisis de red hídrica',
                'Análisis de precipitaciones',
                'Análisis de fluviometría',
                'Análisis de temperatura',
                'Análisis de evapotranspiración',
                'Análisis de cambio climático',
                'Estudio de crecidas',
                'Modelación Hec-Ras',
                'Análisis ECC Art. 11 RSEIA'
            ],
            'Especialista': [
                horas_hidrologia_delimitacion_ai_e,
                horas_hidrologia_morfometria_e,
                horas_hidrologia_red_hidrica_e,
                horas_hidrologia_precipitaciones_e,
                horas_hidrologia_fluviometria_e,
                horas_hidrologia_temperatura_e,
                horas_hidrologia_evapotranspiracion_e,
                horas_hidrologia_cambio_climatico_e,
                horas_hidrologia_crecidas_e,
                horas_hidrologia_hecras_e,
                horas_hidrologia_ecc_e
            ],
            'Jefe Especialidad': [
                horas_hidrologia_delimitacion_ai_je,
                horas_hidrologia_morfometria_je,
                horas_hidrologia_red_hidrica_je,
                horas_hidrologia_precipitaciones_je,
                horas_hidrologia_fluviometria_je,
                horas_hidrologia_temperatura_je,
                horas_hidrologia_evapotranspiracion_je,
                horas_hidrologia_cambio_climatico_je,
                horas_hidrologia_crecidas_je,
                horas_hidrologia_hecras_je,
                horas_hidrologia_ecc_je
            ],
            'Gerente Especialidad': [
                horas_hidrologia_delimitacion_ai_ge,
                horas_hidrologia_morfometria_ge,
                horas_hidrologia_red_hidrica_ge,
                horas_hidrologia_precipitaciones_ge,
                horas_hidrologia_fluviometria_ge,
                horas_hidrologia_temperatura_ge,
                horas_hidrologia_evapotranspiracion_ge,
                horas_hidrologia_cambio_climatico_ge,
                horas_hidrologia_crecidas_ge,
                horas_hidrologia_hecras_ge,
                horas_hidrologia_ecc_ge
            ]
        }
        
        df_hidrologia = pd.DataFrame(datos_hidrologia_tabla)
        
        # Mostrar tabla con las horas
        st.dataframe(df_hidrologia, use_container_width=True)
        
        # Calcular y mostrar totales por estamento
        total_hidrologia_e = sum([
            horas_hidrologia_delimitacion_ai_e,
            horas_hidrologia_morfometria_e,
            horas_hidrologia_red_hidrica_e,
            horas_hidrologia_precipitaciones_e,
            horas_hidrologia_fluviometria_e,
            horas_hidrologia_temperatura_e,
            horas_hidrologia_evapotranspiracion_e,
            horas_hidrologia_cambio_climatico_e,
            horas_hidrologia_crecidas_e,
            horas_hidrologia_hecras_e,
            horas_hidrologia_ecc_e
        ])
        total_hidrologia_je = sum([
            horas_hidrologia_delimitacion_ai_je,
            horas_hidrologia_morfometria_je,
            horas_hidrologia_red_hidrica_je,
            horas_hidrologia_precipitaciones_je,
            horas_hidrologia_fluviometria_je,
            horas_hidrologia_temperatura_je,
            horas_hidrologia_evapotranspiracion_je,
            horas_hidrologia_cambio_climatico_je,
            horas_hidrologia_crecidas_je,
            horas_hidrologia_hecras_je,
            horas_hidrologia_ecc_je
        ])
        total_hidrologia_ge = sum([
            horas_hidrologia_delimitacion_ai_ge,
            horas_hidrologia_morfometria_ge,
            horas_hidrologia_red_hidrica_ge,
            horas_hidrologia_precipitaciones_ge,
            horas_hidrologia_fluviometria_ge,
            horas_hidrologia_temperatura_ge,
            horas_hidrologia_evapotranspiracion_ge,
            horas_hidrologia_cambio_climatico_ge,
            horas_hidrologia_crecidas_ge,
            horas_hidrologia_hecras_ge,
            horas_hidrologia_ecc_ge
        ])
        
        # Mostrar totales como métricas
        col_total1, col_total2, col_total3 = st.columns(3)
        with col_total1:
            st.metric("Total Especialista:", f"{total_hidrologia_e} horas", delta="", delta_color="normal")
        with col_total2:
            st.metric("Total Jefe Especialidad:", f"{total_hidrologia_je} horas", delta="", delta_color="normal")
        with col_total3:
            st.metric("Total Gerente Especialidad:", f"{total_hidrologia_ge} horas", delta="", delta_color="normal")
    
    return {
        'factor_complejidad_hidrologia': factor_complejidad_hidrologia,
        'incluye_hidrologia_delimitacion_ai': incluye_hidrologia_delimitacion_ai,
        'horas_hidrologia_delimitacion_ai_e': horas_hidrologia_delimitacion_ai_e,
        'horas_hidrologia_delimitacion_ai_je': horas_hidrologia_delimitacion_ai_je,
        'horas_hidrologia_delimitacion_ai_ge': horas_hidrologia_delimitacion_ai_ge,
        
        'incluye_hidrologia_morfometria': incluye_hidrologia_morfometria,
        'horas_hidrologia_morfometria_e': horas_hidrologia_morfometria_e,
        'horas_hidrologia_morfometria_je': horas_hidrologia_morfometria_je,
        'horas_hidrologia_morfometria_ge': horas_hidrologia_morfometria_ge,
        
        'incluye_hidrologia_red_hidrica': incluye_hidrologia_red_hidrica,
        'horas_hidrologia_red_hidrica_e': horas_hidrologia_red_hidrica_e,
        'horas_hidrologia_red_hidrica_je': horas_hidrologia_red_hidrica_je,
        'horas_hidrologia_red_hidrica_ge': horas_hidrologia_red_hidrica_ge,
        
        'num_estaciones_precipitaciones': num_estaciones_precipitaciones,
        'incluye_hidrologia_precipitaciones': incluye_hidrologia_precipitaciones,
        'horas_hidrologia_precipitaciones_e': horas_hidrologia_precipitaciones_e,
        'horas_hidrologia_precipitaciones_je': horas_hidrologia_precipitaciones_je,
        'horas_hidrologia_precipitaciones_ge': horas_hidrologia_precipitaciones_ge,
        
        'num_estaciones_fluviometria': num_estaciones_fluviometria,
        'incluye_hidrologia_fluviometria': incluye_hidrologia_fluviometria,
        'horas_hidrologia_fluviometria_e': horas_hidrologia_fluviometria_e,
        'horas_hidrologia_fluviometria_je': horas_hidrologia_fluviometria_je,
        'horas_hidrologia_fluviometria_ge': horas_hidrologia_fluviometria_ge,
        
        'num_estaciones_temperatura': num_estaciones_temperatura,
        'incluye_hidrologia_temperatura': incluye_hidrologia_temperatura,
        'horas_hidrologia_temperatura_e': horas_hidrologia_temperatura_e,
        'horas_hidrologia_temperatura_je': horas_hidrologia_temperatura_je,
        'horas_hidrologia_temperatura_ge': horas_hidrologia_temperatura_ge,
        
        'num_estaciones_evapotranspiracion': num_estaciones_evapotranspiracion,
        'incluye_hidrologia_evapotranspiracion': incluye_hidrologia_evapotranspiracion,
        'horas_hidrologia_evapotranspiracion_e': horas_hidrologia_evapotranspiracion_e,
        'horas_hidrologia_evapotranspiracion_je': horas_hidrologia_evapotranspiracion_je,
        'horas_hidrologia_evapotranspiracion_ge': horas_hidrologia_evapotranspiracion_ge,
        
        'incluye_hidrologia_cambio_climatico': incluye_hidrologia_cambio_climatico,
        'horas_hidrologia_cambio_climatico_e': horas_hidrologia_cambio_climatico_e,
        'horas_hidrologia_cambio_climatico_je': horas_hidrologia_cambio_climatico_je,
        'horas_hidrologia_cambio_climatico_ge': horas_hidrologia_cambio_climatico_ge,
        
        'num_cauces_crecidas': num_cauces_crecidas,
        'incluye_hidrologia_crecidas': incluye_hidrologia_crecidas,
        'horas_hidrologia_crecidas_e': horas_hidrologia_crecidas_e,
        'horas_hidrologia_crecidas_je': horas_hidrologia_crecidas_je,
        'horas_hidrologia_crecidas_ge': horas_hidrologia_crecidas_ge,
        
        'num_cauces_hecras': num_cauces_hecras,
        'incluye_hidrologia_modelacion_hecras': incluye_hidrologia_modelacion_hecras,
        'horas_hidrologia_hecras_e': horas_hidrologia_hecras_e,
        'horas_hidrologia_hecras_je': horas_hidrologia_hecras_je,
        'horas_hidrologia_hecras_ge': horas_hidrologia_hecras_ge,
        
        'incluye_hidrologia_ecc': incluye_hidrologia_ecc,
        'horas_hidrologia_ecc_e': horas_hidrologia_ecc_e,
        'horas_hidrologia_ecc_je': horas_hidrologia_ecc_je,
        'horas_hidrologia_ecc_ge': horas_hidrologia_ecc_ge,
        
        # Totales calculados
        'total_hidrologia_e': total_hidrologia_e,
        'total_hidrologia_je': total_hidrologia_je,
        'total_hidrologia_ge': total_hidrologia_ge
    }

def interfaz_Hidrogeología():
    """Interfaz para informe hidrogeología."""
    with st.expander("🏔️ Hidrogeología", expanded=False):
        col1 = st.columns([1])
        
        with col1[0]:
            # --- 1. Delimitación y justificación AI ---
            incluye_hidro_delimitacion_ai = st.radio("**1. Delimitación y justificación AI**", options=["Sí", "No"], index=0, key="hidro_delimitacion_radio")
            if incluye_hidro_delimitacion_ai == "Sí":
                horas_hidro_delimitacion_ai_e = math.ceil(COSTO_UNITARIO_HIDRO_DELIMITACION_AI_E)
                horas_hidro_delimitacion_ai_je = math.ceil(horas_hidro_delimitacion_ai_e * COSTO_UNITARIO_HIDRO_DELIMITACION_AI_JE)
                horas_hidro_delimitacion_ai_ge = math.ceil(horas_hidro_delimitacion_ai_e * COSTO_UNITARIO_HIDRO_DELIMITACION_AI_GE)
            else:
                horas_hidro_delimitacion_ai_e = 0
                horas_hidro_delimitacion_ai_je = 0
                horas_hidro_delimitacion_ai_ge = 0

            # --- 2. Análisis y procesamiento información hidrogeológica ---
            incluye_hidro_analisis_procesamiento = st.radio("**2. Análisis y procesamiento información hidrogeológica**", options=["Sí", "No"], index=0, key="hidro_analisis_radio")
            if incluye_hidro_analisis_procesamiento == "Sí":
                horas_hidro_analisis_procesamiento_e = math.ceil(COSTO_UNITARIO_HIDRO_ANALISIS_E)
                horas_hidro_analisis_procesamiento_je = math.ceil(horas_hidro_analisis_procesamiento_e * COSTO_UNITARIO_HIDRO_ANALISIS_JE)
                horas_hidro_analisis_procesamiento_ge = math.ceil(horas_hidro_analisis_procesamiento_e * COSTO_UNITARIO_HIDRO_ANALISIS_GE)
            else:
                horas_hidro_analisis_procesamiento_e = 0
                horas_hidro_analisis_procesamiento_je = 0
                horas_hidro_analisis_procesamiento_ge = 0

            # --- 3. Caracterización de unidades hidrogeológicas ---
            incluye_hidro_caracterizacion = st.radio("**3. Caracterización de unidades hidrogeológicas**", options=["Sí", "No"], index=0, key="hidro_caracterizacion_radio")
            if incluye_hidro_caracterizacion == "Sí":
                horas_hidro_caracterizacion_e = math.ceil(COSTO_UNITARIO_HIDRO_CARACTERIZACION_E)
                horas_hidro_caracterizacion_je = math.ceil(horas_hidro_caracterizacion_e * COSTO_UNITARIO_HIDRO_CARACTERIZACION_JE)
                horas_hidro_caracterizacion_ge = math.ceil(horas_hidro_caracterizacion_e * COSTO_UNITARIO_HIDRO_CARACTERIZACION_GE)
            else:
                horas_hidro_caracterizacion_e = 0
                horas_hidro_caracterizacion_je = 0
                horas_hidro_caracterizacion_ge = 0

            # --- 4. Parámetros hidráulicos e hidrogeológicos ---
            incluye_hidro_parametros = st.radio("**4. Parámetros hidráulicos e hidrogeológicos**", options=["Sí", "No"], index=0, key="hidro_parametros_radio")
            if incluye_hidro_parametros == "Sí":
                horas_hidro_parametros_e = math.ceil(COSTO_UNITARIO_HIDRO_PARAMETROS_E)
                horas_hidro_parametros_je = math.ceil(horas_hidro_parametros_e * COSTO_UNITARIO_HIDRO_PARAMETROS_JE)
                horas_hidro_parametros_ge = math.ceil(horas_hidro_parametros_e * COSTO_UNITARIO_HIDRO_PARAMETROS_GE)
            else:
                horas_hidro_parametros_e = 0
                horas_hidro_parametros_je = 0
                horas_hidro_parametros_ge = 0

            # --- 5. Escurrimiento subterráneo ---
            incluye_hidro_escurrimiento = st.radio("**5. Escurrimiento subterráneo**", options=["Sí", "No"], index=0, key="hidro_escurrimiento_radio")
            if incluye_hidro_escurrimiento == "Sí":
                horas_hidro_escurrimiento_e = math.ceil(COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_E)
                horas_hidro_escurrimiento_je = math.ceil(horas_hidro_escurrimiento_e * COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_JE)
                horas_hidro_escurrimiento_ge = math.ceil(horas_hidro_escurrimiento_e * COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_GE)
            else:
                horas_hidro_escurrimiento_e = 0
                horas_hidro_escurrimiento_je = 0
                horas_hidro_escurrimiento_ge = 0

            # --- 6. Interacción con aguas superficiales ---
            incluye_hidro_interaccion = st.radio("**6. Interacción con aguas superficiales**", options=["Sí", "No"], index=0, key="hidro_interaccion_radio")
            if incluye_hidro_interaccion == "Sí":
                horas_hidro_interaccion_e = math.ceil(COSTO_UNITARIO_HIDRO_INTERACCION_E)
                horas_hidro_interaccion_je = math.ceil(horas_hidro_interaccion_e * COSTO_UNITARIO_HIDRO_INTERACCION_JE)
                horas_hidro_interaccion_ge = math.ceil(horas_hidro_interaccion_e * COSTO_UNITARIO_HIDRO_INTERACCION_GE)
            else:
                horas_hidro_interaccion_e = 0
                horas_hidro_interaccion_je = 0
                horas_hidro_interaccion_ge = 0

            # --- 7. Geología estructural ---
            incluye_hidro_geologia = st.radio("**7. Geología estructural**", options=["Sí", "No"], index=0, key="hidro_geologia_radio")
            if incluye_hidro_geologia == "Sí":
                horas_hidro_geologia_e = math.ceil(COSTO_UNITARIO_HIDRO_GEOLOGIA_E)
                horas_hidro_geologia_je = math.ceil(horas_hidro_geologia_e * COSTO_UNITARIO_HIDRO_GEOLOGIA_JE)
                horas_hidro_geologia_ge = math.ceil(horas_hidro_geologia_e * COSTO_UNITARIO_HIDRO_GEOLOGIA_GE)
            else:
                horas_hidro_geologia_e = 0
                horas_hidro_geologia_je = 0
                horas_hidro_geologia_ge = 0

            # --- 8. Mapas y perfiles hidrogeológicos ---
            col_map1, col_map2 = st.columns([2, 1])
            with col_map1:
                incluye_hidro_mapas = st.radio("**8. Mapas y perfiles hidrogeológicos**", options=["Sí", "No"], index=0, key="hidro_mapas_radio")
            with col_map2:
                num_perfiles = st.number_input("N° perfiles", min_value=0, step=1, value=3, key="num_perfiles_hidro")
            if incluye_hidro_mapas == "Sí":
                horas_hidro_mapas_e = math.ceil(COSTO_UNITARIO_HIDRO_MAPAS_E * num_perfiles)
                horas_hidro_mapas_je = math.ceil(horas_hidro_mapas_e * COSTO_UNITARIO_HIDRO_MAPAS_JE)
                horas_hidro_mapas_ge = math.ceil(horas_hidro_mapas_e * COSTO_UNITARIO_HIDRO_MAPAS_GE)
            else:
                horas_hidro_mapas_e = 0
                horas_hidro_mapas_je = 0
                horas_hidro_mapas_ge = 0

            # --- 9. Análisis ECC Art. 11 RSEIA ---
            incluye_hidro_ecc = st.radio("**9. Análisis ECC Art. 11 RSEIA**", options=["Sí", "No"], index=0, key="hidro_ecc_radio")
            if incluye_hidro_ecc == "Sí":
                horas_hidro_ecc_e = math.ceil(COSTO_UNITARIO_HIDRO_ECC_E)
                horas_hidro_ecc_je = math.ceil(horas_hidro_ecc_e * COSTO_UNITARIO_HIDRO_ECC_JE)
                horas_hidro_ecc_ge = math.ceil(horas_hidro_ecc_e * COSTO_UNITARIO_HIDRO_ECC_GE)
            else:
                horas_hidro_ecc_e = 0
                horas_hidro_ecc_je = 0
                horas_hidro_ecc_ge = 0

            # --- FACTOR DE COMPLEJIDAD GENERAL ---
            st.markdown("---")
            factor_complejidad_hidro = st.number_input("**Factor de complejidad general para hidrogeología**", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="factor_complejidad_hidro_general")
            
            # Aplicar el factor de complejidad general a todas las horas
            horas_hidro_delimitacion_ai_e = math.ceil(horas_hidro_delimitacion_ai_e * factor_complejidad_hidro)
            horas_hidro_delimitacion_ai_je = math.ceil(horas_hidro_delimitacion_ai_e * COSTO_UNITARIO_HIDRO_DELIMITACION_AI_JE)
            horas_hidro_delimitacion_ai_ge = math.ceil(horas_hidro_delimitacion_ai_e * COSTO_UNITARIO_HIDRO_DELIMITACION_AI_GE)
            
            horas_hidro_analisis_procesamiento_e = math.ceil(horas_hidro_analisis_procesamiento_e * factor_complejidad_hidro)
            horas_hidro_analisis_procesamiento_je = math.ceil(horas_hidro_analisis_procesamiento_e * COSTO_UNITARIO_HIDRO_ANALISIS_JE)
            horas_hidro_analisis_procesamiento_ge = math.ceil(horas_hidro_analisis_procesamiento_e * COSTO_UNITARIO_HIDRO_ANALISIS_GE)
            
            horas_hidro_caracterizacion_e = math.ceil(horas_hidro_caracterizacion_e * factor_complejidad_hidro)
            horas_hidro_caracterizacion_je = math.ceil(horas_hidro_caracterizacion_e * COSTO_UNITARIO_HIDRO_CARACTERIZACION_JE)
            horas_hidro_caracterizacion_ge = math.ceil(horas_hidro_caracterizacion_e * COSTO_UNITARIO_HIDRO_CARACTERIZACION_GE)
            
            horas_hidro_parametros_e = math.ceil(horas_hidro_parametros_e * factor_complejidad_hidro)
            horas_hidro_parametros_je = math.ceil(horas_hidro_parametros_e * COSTO_UNITARIO_HIDRO_PARAMETROS_JE)
            horas_hidro_parametros_ge = math.ceil(horas_hidro_parametros_e * COSTO_UNITARIO_HIDRO_PARAMETROS_GE)
            
            horas_hidro_escurrimiento_e = math.ceil(horas_hidro_escurrimiento_e * factor_complejidad_hidro)
            horas_hidro_escurrimiento_je = math.ceil(horas_hidro_escurrimiento_e * COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_JE)
            horas_hidro_escurrimiento_ge = math.ceil(horas_hidro_escurrimiento_e * COSTO_UNITARIO_HIDRO_ESCURRIMIENTO_GE)
            
            horas_hidro_interaccion_e = math.ceil(horas_hidro_interaccion_e * factor_complejidad_hidro)
            horas_hidro_interaccion_je = math.ceil(horas_hidro_interaccion_e * COSTO_UNITARIO_HIDRO_INTERACCION_JE)
            horas_hidro_interaccion_ge = math.ceil(horas_hidro_interaccion_e * COSTO_UNITARIO_HIDRO_INTERACCION_GE)
            
            horas_hidro_geologia_e = math.ceil(horas_hidro_geologia_e * factor_complejidad_hidro)
            horas_hidro_geologia_je = math.ceil(horas_hidro_geologia_e * COSTO_UNITARIO_HIDRO_GEOLOGIA_JE)
            horas_hidro_geologia_ge = math.ceil(horas_hidro_geologia_e * COSTO_UNITARIO_HIDRO_GEOLOGIA_GE)
            
            horas_hidro_mapas_e = math.ceil(horas_hidro_mapas_e * factor_complejidad_hidro)
            horas_hidro_mapas_je = math.ceil(horas_hidro_mapas_e * COSTO_UNITARIO_HIDRO_MAPAS_JE)
            horas_hidro_mapas_ge = math.ceil(horas_hidro_mapas_e * COSTO_UNITARIO_HIDRO_MAPAS_GE)
            
            horas_hidro_ecc_e = math.ceil(horas_hidro_ecc_e * factor_complejidad_hidro)
            horas_hidro_ecc_je = math.ceil(horas_hidro_ecc_e * COSTO_UNITARIO_HIDRO_ECC_JE)
            horas_hidro_ecc_ge = math.ceil(horas_hidro_ecc_e * COSTO_UNITARIO_HIDRO_ECC_GE)

        # --- SECCIÓN DE HORAS ESTIMADAS Y TOTALES ---

        st.markdown("**Horas estimadas - Hidrogeología**")
        
        # Crear DataFrame para mostrar las horas de manera organizada
        datos_hidro_tabla = {
            'Servicio': [
                'Delimitación y justificación AI',
                'Análisis y procesamiento información hidrogeológica',
                'Caracterización de unidades hidrogeológicas',
                'Parámetros hidráulicos e hidrogeológicos',
                'Escurrimiento subterráneo',
                'Interacción con aguas superficiales',
                'Geología estructural',
                'Mapas y perfiles hidrogeológicos',
                'Análisis ECC Art. 11 RSEIA'
            ],
            'Especialista': [
                horas_hidro_delimitacion_ai_e,
                horas_hidro_analisis_procesamiento_e,
                horas_hidro_caracterizacion_e,
                horas_hidro_parametros_e,
                horas_hidro_escurrimiento_e,
                horas_hidro_interaccion_e,
                horas_hidro_geologia_e,
                horas_hidro_mapas_e,
                horas_hidro_ecc_e
            ],
            'Jefe Especialidad': [
                horas_hidro_delimitacion_ai_je,
                horas_hidro_analisis_procesamiento_je,
                horas_hidro_caracterizacion_je,
                horas_hidro_parametros_je,
                horas_hidro_escurrimiento_je,
                horas_hidro_interaccion_je,
                horas_hidro_geologia_je,
                horas_hidro_mapas_je,
                horas_hidro_ecc_je
            ],
            'Gerente Especialidad': [
                horas_hidro_delimitacion_ai_ge,
                horas_hidro_analisis_procesamiento_ge,
                horas_hidro_caracterizacion_ge,
                horas_hidro_parametros_ge,
                horas_hidro_escurrimiento_ge,
                horas_hidro_interaccion_ge,
                horas_hidro_geologia_ge,
                horas_hidro_mapas_ge,
                horas_hidro_ecc_ge
            ]
        }
        
        df_hidro = pd.DataFrame(datos_hidro_tabla)
        
        # Mostrar tabla con las horas
        st.dataframe(df_hidro, use_container_width=True)
        
        # Calcular y mostrar totales por estamento
        total_hidro_e = sum([
            horas_hidro_delimitacion_ai_e,
            horas_hidro_analisis_procesamiento_e,
            horas_hidro_caracterizacion_e,
            horas_hidro_parametros_e,
            horas_hidro_escurrimiento_e,
            horas_hidro_interaccion_e,
            horas_hidro_geologia_e,
            horas_hidro_mapas_e,
            horas_hidro_ecc_e
        ])
        total_hidro_je = sum([
            horas_hidro_delimitacion_ai_je,
            horas_hidro_analisis_procesamiento_je,
            horas_hidro_caracterizacion_je,
            horas_hidro_parametros_je,
            horas_hidro_escurrimiento_je,
            horas_hidro_interaccion_je,
            horas_hidro_geologia_je,
            horas_hidro_mapas_je,
            horas_hidro_ecc_je
        ])
        total_hidro_ge = sum([
            horas_hidro_delimitacion_ai_ge,
            horas_hidro_analisis_procesamiento_ge,
            horas_hidro_caracterizacion_ge,
            horas_hidro_parametros_ge,
            horas_hidro_escurrimiento_ge,
            horas_hidro_interaccion_ge,
            horas_hidro_geologia_ge,
            horas_hidro_mapas_ge,
            horas_hidro_ecc_ge
        ])
        
        # Mostrar totales como métricas
        col_total1, col_total2, col_total3 = st.columns(3)
        with col_total1:
            st.metric("Total Especialista:", f"{total_hidro_e} horas", delta="", delta_color="normal")
        with col_total2:
            st.metric("Total Jefe Especialidad:", f"{total_hidro_je} horas", delta="", delta_color="normal")
        with col_total3:
            st.metric("Total Gerente Especialidad:", f"{total_hidro_ge} horas", delta="", delta_color="normal")
    
    return {
        'factor_complejidad_hidro': factor_complejidad_hidro,
        'incluye_hidro_delimitacion_ai': incluye_hidro_delimitacion_ai,
        'horas_hidro_delimitacion_ai_e': horas_hidro_delimitacion_ai_e,
        'horas_hidro_delimitacion_ai_je': horas_hidro_delimitacion_ai_je,
        'horas_hidro_delimitacion_ai_ge': horas_hidro_delimitacion_ai_ge,
        
        'incluye_hidro_analisis_procesamiento': incluye_hidro_analisis_procesamiento,
        'horas_hidro_analisis_procesamiento_e': horas_hidro_analisis_procesamiento_e,
        'horas_hidro_analisis_procesamiento_je': horas_hidro_analisis_procesamiento_je,
        'horas_hidro_analisis_procesamiento_ge': horas_hidro_analisis_procesamiento_ge,
        
        'incluye_hidro_caracterizacion': incluye_hidro_caracterizacion,
        'horas_hidro_caracterizacion_e': horas_hidro_caracterizacion_e,
        'horas_hidro_caracterizacion_je': horas_hidro_caracterizacion_je,
        'horas_hidro_caracterizacion_ge': horas_hidro_caracterizacion_ge,
        
        'incluye_hidro_parametros': incluye_hidro_parametros,
        'horas_hidro_parametros_e': horas_hidro_parametros_e,
        'horas_hidro_parametros_je': horas_hidro_parametros_je,
        'horas_hidro_parametros_ge': horas_hidro_parametros_ge,
        
        'incluye_hidro_escurrimiento': incluye_hidro_escurrimiento,
        'horas_hidro_escurrimiento_e': horas_hidro_escurrimiento_e,
        'horas_hidro_escurrimiento_je': horas_hidro_escurrimiento_je,
        'horas_hidro_escurrimiento_ge': horas_hidro_escurrimiento_ge,
        
        'incluye_hidro_interaccion': incluye_hidro_interaccion,
        'horas_hidro_interaccion_e': horas_hidro_interaccion_e,
        'horas_hidro_interaccion_je': horas_hidro_interaccion_je,
        'horas_hidro_interaccion_ge': horas_hidro_interaccion_ge,
        
        'incluye_hidro_geologia': incluye_hidro_geologia,
        'horas_hidro_geologia_e': horas_hidro_geologia_e,
        'horas_hidro_geologia_je': horas_hidro_geologia_je,
        'horas_hidro_geologia_ge': horas_hidro_geologia_ge,
        
        'num_perfiles': num_perfiles,
        'incluye_hidro_mapas': incluye_hidro_mapas,
        'horas_hidro_mapas_e': horas_hidro_mapas_e,
        'horas_hidro_mapas_je': horas_hidro_mapas_je,
        'horas_hidro_mapas_ge': horas_hidro_mapas_ge,
        
        'incluye_hidro_ecc': incluye_hidro_ecc,
        'horas_hidro_ecc_e': horas_hidro_ecc_e,
        'horas_hidro_ecc_je': horas_hidro_ecc_je,
        'horas_hidro_ecc_ge': horas_hidro_ecc_ge,
        
        # Totales calculados
        'total_hidro_e': total_hidro_e,
        'total_hidro_je': total_hidro_je,
        'total_hidro_ge': total_hidro_ge
    }

def interfaz_Calidad_de_aguas():
    """Interfaz para informe calidad de aguas."""
    with st.expander("💧 Calidad de Aguas", expanded=False):
        col1 = st.columns([1])
        
        with col1[0]:
            # --- Delimitación y justificación AI ---
            incluye_calidad_delimitacion_ai = st.radio("**1. Delimitación y justificación AI**", options=["Sí", "No"], index=0, key="calidad_delimitacion_radio")
            if incluye_calidad_delimitacion_ai == "Sí":
                horas_calidad_delimitacion_ai_e = math.ceil(COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_E)
                horas_calidad_delimitacion_ai_je = math.ceil(horas_calidad_delimitacion_ai_e * COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_JE)
                horas_calidad_delimitacion_ai_ge = math.ceil(horas_calidad_delimitacion_ai_e * COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_GE)
            else:
                horas_calidad_delimitacion_ai_e = 0
                horas_calidad_delimitacion_ai_je = 0
                horas_calidad_delimitacion_ai_ge = 0

                                    
            # --- Análisis y procesamiento información hidroquímica ---
            col_hid1, col_hid2 = st.columns([2, 1])
            with col_hid1:
                incluye_calidad_hidroquimica = st.radio("**2. Análisis y procesamiento información hidroquímica**", options=["Sí", "No"], index=0, key="calidad_hidroquimica_radio")
            with col_hid2:
                muestras_hidroquimica = st.number_input("N° muestras", min_value=0, step=1, value=1, key="muestras_hidroquimica")
            if incluye_calidad_hidroquimica == "Sí":
                horas_calidad_hidroquimica_e = math.ceil(COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_E * muestras_hidroquimica)
                horas_calidad_hidroquimica_je = math.ceil(horas_calidad_hidroquimica_e * COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_JE)
                horas_calidad_hidroquimica_ge = math.ceil(horas_calidad_hidroquimica_e * COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_GE)
            else:
                horas_calidad_hidroquimica_e = 0
                horas_calidad_hidroquimica_je = 0
                horas_calidad_hidroquimica_ge = 0


            # --- Caracterización hidroquímica ---
            incluye_calidad_caracterizacion = st.radio("**3. Caracterización hidroquímica**", options=["Sí", "No"], index=0, key="calidad_caracterizacion_radio")
            if incluye_calidad_caracterizacion == "Sí":
                horas_calidad_caracterizacion_e = math.ceil(COSTO_UNITARIO_CALIDAD_CARACTERIZACION_E)
                horas_calidad_caracterizacion_je = math.ceil(horas_calidad_caracterizacion_e * COSTO_UNITARIO_CALIDAD_CARACTERIZACION_JE)
                horas_calidad_caracterizacion_ge = math.ceil(horas_calidad_caracterizacion_e * COSTO_UNITARIO_CALIDAD_CARACTERIZACION_GE)
            else:
                horas_calidad_caracterizacion_e = 0
                horas_calidad_caracterizacion_je = 0
                horas_calidad_caracterizacion_ge = 0

               
            # --- Análisis ECC Art. 11 RSEIA ---
            incluye_calidad_analisis_ecc = st.radio("**4. Análisis ECC Art. 11 RSEIA**", options=["Sí", "No"], index=0, key="calidad_ecc_radio")
            if incluye_calidad_analisis_ecc == "Sí":
                horas_calidad_analisis_ecc_e = math.ceil(COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_E)
                horas_calidad_analisis_ecc_je = math.ceil(horas_calidad_analisis_ecc_e * COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_JE)
                horas_calidad_analisis_ecc_ge = math.ceil(horas_calidad_analisis_ecc_e * COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_GE)
            else:
                horas_calidad_analisis_ecc_e = 0
                horas_calidad_analisis_ecc_je = 0
                horas_calidad_analisis_ecc_ge = 0

            # --- FACTOR DE COMPLEJIDAD GENERAL ---
            st.markdown("---")
            factor_complejidad_calidad = st.number_input("**Factor de complejidad general para calidad de aguas**", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="factor_complejidad_calidad_general")
            
            # Aplicar el factor de complejidad general a todas las horas
            horas_calidad_delimitacion_ai_e = math.ceil(horas_calidad_delimitacion_ai_e * factor_complejidad_calidad)
            horas_calidad_delimitacion_ai_je = math.ceil(horas_calidad_delimitacion_ai_e * COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_JE)
            horas_calidad_delimitacion_ai_ge = math.ceil(horas_calidad_delimitacion_ai_e * COSTO_UNITARIO_CALIDAD_DELIMITACION_AI_GE)
            
            horas_calidad_hidroquimica_e = math.ceil(horas_calidad_hidroquimica_e * factor_complejidad_calidad)
            horas_calidad_hidroquimica_je = math.ceil(horas_calidad_hidroquimica_e * COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_JE)
            horas_calidad_hidroquimica_ge = math.ceil(horas_calidad_hidroquimica_e * COSTO_UNITARIO_CALIDAD_HIDROQUIMICA_GE)
            
            horas_calidad_caracterizacion_e = math.ceil(horas_calidad_caracterizacion_e * factor_complejidad_calidad)
            horas_calidad_caracterizacion_je = math.ceil(horas_calidad_caracterizacion_e * COSTO_UNITARIO_CALIDAD_CARACTERIZACION_JE)
            horas_calidad_caracterizacion_ge = math.ceil(horas_calidad_caracterizacion_e * COSTO_UNITARIO_CALIDAD_CARACTERIZACION_GE)
            
            horas_calidad_analisis_ecc_e = math.ceil(horas_calidad_analisis_ecc_e * factor_complejidad_calidad)
            horas_calidad_analisis_ecc_je = math.ceil(horas_calidad_analisis_ecc_e * COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_JE)
            horas_calidad_analisis_ecc_ge = math.ceil(horas_calidad_analisis_ecc_e * COSTO_UNITARIO_CALIDAD_ANALISIS_ECC_GE)
    
        # --- SECCIÓN DE HORAS ESTIMADAS Y TOTALES ---

        st.markdown("**Horas estimadas - Calidad de Aguas**")
        
        # Crear DataFrame para mostrar las horas de manera organizada
        datos_calidad_tabla = {
            'Servicio': [
                'Delimitación y justificación del AI',
                'Análisis y procesamiento información hidroquímica',
                'Caracterización hidroquímica',
                'Análisis ECC Art. 11 RSEIA'
            ],
            'Especialista': [
                horas_calidad_delimitacion_ai_e,
                horas_calidad_hidroquimica_e,
                horas_calidad_caracterizacion_e,
                horas_calidad_analisis_ecc_e
            ],
            'Jefe Especialidad': [
                horas_calidad_delimitacion_ai_je,
                horas_calidad_hidroquimica_je,
                horas_calidad_caracterizacion_je,
                horas_calidad_analisis_ecc_je
            ],
            'Gerente Especialidad': [
                horas_calidad_delimitacion_ai_ge,
                horas_calidad_hidroquimica_ge,
                horas_calidad_caracterizacion_ge,
                horas_calidad_analisis_ecc_ge
            ]
        }
        
        df_calidad = pd.DataFrame(datos_calidad_tabla)
        
        # Mostrar tabla con las horas
        st.dataframe(df_calidad, use_container_width=True)
        
        # Calcular y mostrar totales por estamento
        total_calidad_e = sum([
            horas_calidad_delimitacion_ai_e,
            horas_calidad_hidroquimica_e,
            horas_calidad_caracterizacion_e,
            horas_calidad_analisis_ecc_e
        ])
        total_calidad_je = sum([
            horas_calidad_delimitacion_ai_je,
            horas_calidad_hidroquimica_je,
            horas_calidad_caracterizacion_je,
            horas_calidad_analisis_ecc_je
        ])
        total_calidad_ge = sum([
            horas_calidad_delimitacion_ai_ge,
            horas_calidad_hidroquimica_ge,
            horas_calidad_caracterizacion_ge,
            horas_calidad_analisis_ecc_ge
        ])
        
        # Mostrar totales como métricas
        col_total1, col_total2, col_total3 = st.columns(3)
        with col_total1:
            st.metric("Total Especialista:", f"{total_calidad_e} horas", delta="", delta_color="normal")
        with col_total2:
            st.metric("Total Jefe Especialidad:", f"{total_calidad_je} horas", delta="", delta_color="normal")
        with col_total3:
            st.metric("Total Gerente Especialidad:", f"{total_calidad_ge} horas", delta="", delta_color="normal")
    
    return {
        'factor_complejidad_calidad': factor_complejidad_calidad,
        'incluye_calidad_delimitacion_ai': incluye_calidad_delimitacion_ai,
        'horas_calidad_delimitacion_ai_e': horas_calidad_delimitacion_ai_e,
        'horas_calidad_delimitacion_ai_je': horas_calidad_delimitacion_ai_je,
        'horas_calidad_delimitacion_ai_ge': horas_calidad_delimitacion_ai_ge,
        
        'muestras_hidroquimica': muestras_hidroquimica,
        'incluye_calidad_hidroquimica': incluye_calidad_hidroquimica,
        'horas_calidad_hidroquimica_e': horas_calidad_hidroquimica_e,
        'horas_calidad_hidroquimica_je': horas_calidad_hidroquimica_je,
        'horas_calidad_hidroquimica_ge': horas_calidad_hidroquimica_ge,
        
        'incluye_calidad_caracterizacion': incluye_calidad_caracterizacion,
        'horas_calidad_caracterizacion_e': horas_calidad_caracterizacion_e,
        'horas_calidad_caracterizacion_je': horas_calidad_caracterizacion_je,
        'horas_calidad_caracterizacion_ge': horas_calidad_caracterizacion_ge,
        
        'incluye_calidad_analisis_ecc': incluye_calidad_analisis_ecc,
        'horas_calidad_analisis_ecc_e': horas_calidad_analisis_ecc_e,
        'horas_calidad_analisis_ecc_je': horas_calidad_analisis_ecc_je,
        'horas_calidad_analisis_ecc_ge': horas_calidad_analisis_ecc_ge,
        
        # Totales calculados
        'total_calidad_e': total_calidad_e,
        'total_calidad_je': total_calidad_je,
        'total_calidad_ge': total_calidad_ge
    }

def interfaz_Glaciares():
    """Interfaz para informe glaciares."""
    with st.expander("❄️ Glaciares", expanded=False):
        col1 = st.columns([1])
        
        with col1[0]:
            # --- 1. Delimitación y justificación AI ---
            incluye_delimitacion_ai = st.radio("**1. Delimitación y justificación AI**", options=["Sí", "No"], index=0, key="delimitacion_radio")
            if incluye_delimitacion_ai == "Sí":
                horas_delimitacion_ai_e = math.ceil(COSTO_UNITARIO_DELIMITACION_AI_E)
                horas_delimitacion_ai_je = math.ceil(horas_delimitacion_ai_e * COSTO_UNITARIO_DELIMITACION_AI_JE)
                horas_delimitacion_ai_ge = math.ceil(horas_delimitacion_ai_e * COSTO_UNITARIO_DELIMITACION_AI_GE)
            else:
                horas_delimitacion_ai_e = 0
                horas_delimitacion_ai_je = 0
                horas_delimitacion_ai_ge = 0

            
            # --- 2. Generación de información primaria ---
            incluye_generacion_info = st.radio("**2. Generación de información primaria de glaciares (multiespectral, tipo Sentinel)**", options=["Sí", "No"], index=0, key="generacion_radio")
            if incluye_generacion_info == "Sí":
                horas_generacion_info_e = math.ceil(COSTO_UNITARIO_GENERACION_INFO_E)
                horas_generacion_info_je = math.ceil(horas_generacion_info_e * COSTO_UNITARIO_GENERACION_INFO_JE)
                horas_generacion_info_ge = math.ceil(horas_generacion_info_e * COSTO_UNITARIO_GENERACION_INFO_GE)
            else:
                horas_generacion_info_e = 0
                horas_generacion_info_je = 0
                horas_generacion_info_ge = 0

            
            # --- 3. Revisión de información secundaria ---
            incluye_revision_inventarios = st.radio("**3. Revisión de información secundaria**", options=["Sí", "No"], index=0, key="revision_radio")
            if incluye_revision_inventarios == "Sí":
                horas_revision_inventarios_e = math.ceil(COSTO_UNITARIO_REVISION_INVENTARIOS_E)
                horas_revision_inventarios_je = math.ceil(horas_revision_inventarios_e * COSTO_UNITARIO_REVISION_INVENTARIOS_JE)
                horas_revision_inventarios_ge = math.ceil(horas_revision_inventarios_e * COSTO_UNITARIO_REVISION_INVENTARIOS_GE)
            else:
                horas_revision_inventarios_e = 0
                horas_revision_inventarios_je = 0
                horas_revision_inventarios_ge = 0

            
            # --- 4. Análisis ECC Art. 11 RSEIA ---
            incluye_analisis_ecc = st.radio("**4. Análisis ECC Art. 11 RSEIA**", options=["Sí", "No"], index=0, key="ecc_radio")
            if incluye_analisis_ecc == "Sí":
                horas_analisis_ecc_e = math.ceil(COSTO_UNITARIO_ANALISIS_ECC_E)
                horas_analisis_ecc_je = math.ceil(horas_analisis_ecc_e * COSTO_UNITARIO_ANALISIS_ECC_JE)
                horas_analisis_ecc_ge = math.ceil(horas_analisis_ecc_e * COSTO_UNITARIO_ANALISIS_ECC_GE)
            else:
                horas_analisis_ecc_e = 0
                horas_analisis_ecc_je = 0
                horas_analisis_ecc_ge = 0

            # --- FACTOR DE COMPLEJIDAD GENERAL ---
            st.markdown("---")
            factor_complejidad_glaciares = st.number_input("**Factor de complejidad general para glaciares**", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="factor_complejidad_glaciares_general")
            
            # Aplicar el factor de complejidad general a todas las horas
            horas_delimitacion_ai_e = math.ceil(horas_delimitacion_ai_e * factor_complejidad_glaciares)
            horas_delimitacion_ai_je = math.ceil(horas_delimitacion_ai_e * COSTO_UNITARIO_DELIMITACION_AI_JE)
            horas_delimitacion_ai_ge = math.ceil(horas_delimitacion_ai_e * COSTO_UNITARIO_DELIMITACION_AI_GE)
            
            horas_generacion_info_e = math.ceil(horas_generacion_info_e * factor_complejidad_glaciares)
            horas_generacion_info_je = math.ceil(horas_generacion_info_e * COSTO_UNITARIO_GENERACION_INFO_JE)
            horas_generacion_info_ge = math.ceil(horas_generacion_info_e * COSTO_UNITARIO_GENERACION_INFO_GE)
            
            horas_revision_inventarios_e = math.ceil(horas_revision_inventarios_e * factor_complejidad_glaciares)
            horas_revision_inventarios_je = math.ceil(horas_revision_inventarios_e * COSTO_UNITARIO_REVISION_INVENTARIOS_JE)
            horas_revision_inventarios_ge = math.ceil(horas_revision_inventarios_e * COSTO_UNITARIO_REVISION_INVENTARIOS_GE)
            
            horas_analisis_ecc_e = math.ceil(horas_analisis_ecc_e * factor_complejidad_glaciares)
            horas_analisis_ecc_je = math.ceil(horas_analisis_ecc_e * COSTO_UNITARIO_ANALISIS_ECC_JE)
            horas_analisis_ecc_ge = math.ceil(horas_analisis_ecc_e * COSTO_UNITARIO_ANALISIS_ECC_GE)

        # --- SECCIÓN DE HORAS ESTIMADAS Y TOTALES ---
        st.markdown("**Horas estimadas - Glaciares**")
        
        # Crear DataFrame para mostrar las horas de manera organizada
        datos_glaciares_tabla = {
            'Servicio': [
                'Delimitación y justificación AI',
                'Generación de información primaria de glaciares',
                'Revisión de información secundaria de glaciares',
                'Análisis ECC Art. 11 RSEIA'
            ],
            'Especialista': [
                horas_delimitacion_ai_e,
                horas_generacion_info_e,
                horas_revision_inventarios_e,
                horas_analisis_ecc_e
            ],
            'Jefe Especialidad': [
                horas_delimitacion_ai_je,
                horas_generacion_info_je,
                horas_revision_inventarios_je,
                horas_analisis_ecc_je
            ],
            'Gerente Especialidad': [
                horas_delimitacion_ai_ge,
                horas_generacion_info_ge,
                horas_revision_inventarios_ge,
                horas_analisis_ecc_ge
            ]
        }
        
        df_glaciares = pd.DataFrame(datos_glaciares_tabla)
        
        # Mostrar tabla con las horas
        st.dataframe(df_glaciares, use_container_width=True)
        
        # Calcular y mostrar totales por estamento
        total_glaciares_e = sum([
            horas_delimitacion_ai_e,
            horas_generacion_info_e,
            horas_revision_inventarios_e,
            horas_analisis_ecc_e
        ])
        total_glaciares_je = sum([
            horas_delimitacion_ai_je,
            horas_generacion_info_je,
            horas_revision_inventarios_je,
            horas_analisis_ecc_je
        ])
        total_glaciares_ge = sum([
            horas_delimitacion_ai_ge,
            horas_generacion_info_ge,
            horas_revision_inventarios_ge,
            horas_analisis_ecc_ge
        ])
        
        # Mostrar totales como métricas
        col_total1, col_total2, col_total3 = st.columns(3)
        with col_total1:
            st.metric("Total Especialista:", f"{total_glaciares_e} horas", delta="", delta_color="normal")
        with col_total2:
            st.metric("Total Jefe Especialidad:", f"{total_glaciares_je} horas", delta="", delta_color="normal")
        with col_total3:
            st.metric("Total Gerente Especialidad:", f"{total_glaciares_ge} horas", delta="", delta_color="normal")
    
    return {
        'factor_complejidad_glaciares': factor_complejidad_glaciares,
        'incluye_delimitacion_ai': incluye_delimitacion_ai,
        'horas_delimitacion_ai_e': horas_delimitacion_ai_e,
        'horas_delimitacion_ai_je': horas_delimitacion_ai_je,
        'horas_delimitacion_ai_ge': horas_delimitacion_ai_ge,
        
        'incluye_generacion_info': incluye_generacion_info,
        'horas_generacion_info_e': horas_generacion_info_e,
        'horas_generacion_info_je': horas_generacion_info_je,
        'horas_generacion_info_ge': horas_generacion_info_ge,
        
        'incluye_revision_inventarios': incluye_revision_inventarios,
        'horas_revision_inventarios_e': horas_revision_inventarios_e,
        'horas_revision_inventarios_je': horas_revision_inventarios_je,
        'horas_revision_inventarios_ge': horas_revision_inventarios_ge,
        
        'incluye_analisis_ecc': incluye_analisis_ecc,
        'horas_analisis_ecc_e': horas_analisis_ecc_e,
        'horas_analisis_ecc_je': horas_analisis_ecc_je,
        'horas_analisis_ecc_ge': horas_analisis_ecc_ge,
        
        # Totales calculados
        'total_glaciares_e': total_glaciares_e,
        'total_glaciares_je': total_glaciares_je,
        'total_glaciares_ge': total_glaciares_ge
    }

def interfaz_Otros_Servicios():
    """Interfaz para otros servicios de recurso hídrico."""
    with st.expander("🔧 Modelación Hidrogeológica", expanded=False):
        col1 = st.columns([1])
        
        with col1[0]:
            # --- Revisión modelos numérico ---
            col_num1, col_num2 = st.columns([3, 1])
            with col_num1:
                incluye_revision_numerico = st.radio("**1. Revisión de modelo numérico**", options=["Sí", "No"], index=0, key="numerico_radio")
            with col_num2:
                factor_complejidad_numerico = st.number_input("Factor complejidad", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="numerico")
            if incluye_revision_numerico == "Sí":
                horas_revision_numerico_e = math.ceil(COSTO_UNITARIO_REVISION_NUMERICO_E * factor_complejidad_numerico)
                horas_revision_numerico_je = math.ceil(COSTO_UNITARIO_REVISION_NUMERICO_JE * factor_complejidad_numerico)
                horas_revision_numerico_ge = math.ceil(horas_revision_numerico_e * COSTO_UNITARIO_REVISION_NUMERICO_GE)
            else:
                horas_revision_numerico_e = 0
                horas_revision_numerico_je = 0
                horas_revision_numerico_ge = 0

            
            # --- Revisión modelos conceptual ---
            col_con1, col_con2 = st.columns([3, 1])
            with col_con1:
                incluye_revision_conceptual = st.radio("**2. Revisión de modelo conceptual** ¿Incluye?", options=["Sí", "No"], index=0, key="conceptual_radio")
            with col_con2:
                factor_complejidad_conceptual = st.number_input("Factor complejidad", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="conceptual")
            if incluye_revision_conceptual == "Sí":
                horas_revision_conceptual_e = math.ceil(COSTO_UNITARIO_REVISION_CONCEPTUAL_E * factor_complejidad_conceptual)
                horas_revision_conceptual_je = math.ceil(COSTO_UNITARIO_REVISION_CONCEPTUAL_JE * factor_complejidad_conceptual)
                horas_revision_conceptual_ge = math.ceil(horas_revision_conceptual_e * COSTO_UNITARIO_REVISION_CONCEPTUAL_GE)
            else:
                horas_revision_conceptual_e = 0
                horas_revision_conceptual_je = 0
                horas_revision_conceptual_ge = 0

            
            # --- Revisión PAT y/o Barrera hidráulica ---
            col_pat1, col_pat2 = st.columns([3, 1])
            with col_pat1:
                incluye_pat_barrera = st.radio("**3. Revisión de plan de alerta temprana (PAT) y/o medidas de prevención y mitigación**", options=["Sí", "No"], index=1, key="pat_radio")
            with col_pat2:
                factor_complejidad_pat = st.number_input("Factor complejidad", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="pat")
            if incluye_pat_barrera == "Sí":
                horas_pat_barrera_e = math.ceil(COSTO_UNITARIO_PAT_BARRERA_E * factor_complejidad_pat)
                horas_pat_barrera_je = math.ceil(COSTO_UNITARIO_PAT_BARRERA_JE * factor_complejidad_pat)
                horas_pat_barrera_ge = math.ceil(horas_pat_barrera_e * COSTO_UNITARIO_PAT_BARRERA_GE)
            else:
                horas_pat_barrera_e = 0
                horas_pat_barrera_je = 0
                horas_pat_barrera_ge = 0

            
            # --- Desarrollo de modelos conceptual ---
            col_des1, col_des2 = st.columns([3, 1])
            with col_des1:
                incluye_desarrollo_conceptual = st.radio("**4. Desarrollo de modelo conceptual**", options=["Sí", "No"], index=1, key="desarrollo_radio")
            with col_des2:
                factor_complejidad_desarrollo = st.number_input("Factor complejidad", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="desarrollo")
            if incluye_desarrollo_conceptual == "Sí":
                horas_desarrollo_conceptual_e = math.ceil(COSTO_UNITARIO_DESARROLLO_CONCEPTUAL_E * factor_complejidad_desarrollo)
                horas_desarrollo_conceptual_je = math.ceil(COSTO_UNITARIO_DESARROLLO_CONCEPTUAL_JE * factor_complejidad_desarrollo)
                horas_desarrollo_conceptual_ge = math.ceil(horas_desarrollo_conceptual_e * COSTO_UNITARIO_DESARROLLO_CONCEPTUAL_GE)
            else:
                horas_desarrollo_conceptual_e = 0
                horas_desarrollo_conceptual_je = 0
                horas_desarrollo_conceptual_ge = 0

        # --- SECCIÓN DE HORAS ESTIMADAS Y TOTALES ---
        st.markdown("**Horas estimadas - Modelación Hidrogeológica**")
        
        # Crear DataFrame para mostrar las horas de manera organizada
        datos_otros_tabla = {
            'Servicio': [
                'Revisión modelos numérico',
                'Revisión modelos conceptual',
                'Revisión PAT y/o Barrera hidráulica',
                'Desarrollo de modelos conceptual'
            ],
            'Especialista': [
                horas_revision_numerico_e,
                horas_revision_conceptual_e,
                horas_pat_barrera_e,
                horas_desarrollo_conceptual_e
            ],
            'Jefe Especialidad': [
                horas_revision_numerico_je,
                horas_revision_conceptual_je,
                horas_pat_barrera_je,
                horas_desarrollo_conceptual_je
            ],
            'Gerente Especialidad': [
                horas_revision_numerico_ge,
                horas_revision_conceptual_ge,
                horas_pat_barrera_ge,
                horas_desarrollo_conceptual_ge
            ]
        }
        
        df_otros = pd.DataFrame(datos_otros_tabla)
        
        # Mostrar tabla con las horas
        st.dataframe(df_otros, use_container_width=True)
        
        # Calcular y mostrar totales por estamento
        total_otros_e = sum([
            horas_revision_numerico_e,
            horas_revision_conceptual_e,
            horas_pat_barrera_e,
            horas_desarrollo_conceptual_e
        ])
        total_otros_je = sum([
            horas_revision_numerico_je,
            horas_revision_conceptual_je,
            horas_pat_barrera_je,
            horas_desarrollo_conceptual_je
        ])
        total_otros_ge = sum([
            horas_revision_numerico_ge,
            horas_revision_conceptual_ge,
            horas_pat_barrera_ge,
            horas_desarrollo_conceptual_ge
        ])
        
        # Mostrar totales como métricas
        col_total1, col_total2, col_total3 = st.columns(3)
        with col_total1:
            st.metric("Total Especialista:", f"{total_otros_e} horas", delta="", delta_color="normal")
        with col_total2:
            st.metric("Total Jefe Especialidad:", f"{total_otros_je} horas", delta="", delta_color="normal")
        with col_total3:
            st.metric("Total Gerente Especialidad:", f"{total_otros_ge} horas", delta="", delta_color="normal")
    
    return {
        'factor_complejidad_numerico': factor_complejidad_numerico,
        'incluye_revision_numerico': incluye_revision_numerico,
        'horas_revision_numerico_e': horas_revision_numerico_e,
        'horas_revision_numerico_je': horas_revision_numerico_je,
        'horas_revision_numerico_ge': horas_revision_numerico_ge,
        
        'factor_complejidad_conceptual': factor_complejidad_conceptual,
        'incluye_revision_conceptual': incluye_revision_conceptual,
        'horas_revision_conceptual_e': horas_revision_conceptual_e,
        'horas_revision_conceptual_je': horas_revision_conceptual_je,
        'horas_revision_conceptual_ge': horas_revision_conceptual_ge,
        
        'factor_complejidad_pat': factor_complejidad_pat,
        'incluye_pat_barrera': incluye_pat_barrera,
        'horas_pat_barrera_e': horas_pat_barrera_e,
        'horas_pat_barrera_je': horas_pat_barrera_je,
        'horas_pat_barrera_ge': horas_pat_barrera_ge,
        
        'factor_complejidad_desarrollo': factor_complejidad_desarrollo,
        'incluye_desarrollo_conceptual': incluye_desarrollo_conceptual,
        'horas_desarrollo_conceptual_e': horas_desarrollo_conceptual_e,
        'horas_desarrollo_conceptual_je': horas_desarrollo_conceptual_je,
        'horas_desarrollo_conceptual_ge': horas_desarrollo_conceptual_ge,
        
        # Totales calculados
        'total_otros_e': total_otros_e,
        'total_otros_je': total_otros_je,
        'total_otros_ge': total_otros_ge
    }

# =============================================================================
# 6. INTERFAZ DE USUARIO - SECCIÓN 1: INFORMACIÓN GENERAL
# =============================================================================
datos_generales = interfaz_informacion_general(comunas_df, regiones)

# =============================================================================
# 7. INTERFAZ DE USUARIO - SECCIÓN 2: SERVICIOS DE RECURSO HÍDRICO
# =============================================================================
datos_hidrologia = interfaz_Hidrología()
datos_hidrogeologia = interfaz_Hidrogeología()
datos_calidad = interfaz_Calidad_de_aguas()
datos_glaciares = interfaz_Glaciares()
datos_otros = interfaz_Otros_Servicios()

# =============================================================================
# 8. INTERFAZ DE USUARIO - SECCIÓN 3: TERRENO Y ACTIVIDADES ESPECÍFICAS
# =============================================================================
with st.expander("🏔️ Terreno y actividades específicas", expanded=False):
    col1 = st.columns([1])
    
    with col1[0]:
        # --- SUBSECCIÓN 3.1: TERRENO ---
        terreno_dias = st.number_input("**Campañas en terreno [n° de días]**", min_value=0, step=1, value=1)
        num_especialistas_terreno = st.number_input("**N° de especialistas**", min_value=1, step=1, value=1, key="num_especialistas_terreno")
        
        # Participación por estamento
        col_ter1, col_ter2, col_ter3 = st.columns(3)
        with col_ter1:
            terreno_e = st.checkbox("Eespecialista", value=True)
        with col_ter2:
            terreno_je = st.checkbox("Jefe de especialidad", value=False)
        with col_ter3:
            terreno_ge = st.checkbox("Gerente de especialistas", value=False)
        
        # Cálculo de horas de terreno (10 horas por día)
        terreno_eh = int((HORAS_POR_DIA_TERRENO * terreno_dias * num_especialistas_terreno) * (1 if terreno_e else 0))
        terreno_jeh = int((HORAS_POR_DIA_TERRENO * terreno_dias) * (1 if terreno_je else 0))
        terreno_geh = int((HORAS_POR_DIA_TERRENO * terreno_dias) * (1 if terreno_ge else 0))
        
        # --- Actividades específicas de terreno ---
        acreditacion_horas = st.number_input("**Acreditación [n° horas]**", min_value=0, step=1, value=0)
        
        # Toma de muestras con factor de complejidad
        col_mue1, col_mue2 = st.columns([2, 1])
        with col_mue1:
            muestras_cantidad = st.number_input("**Toma de muestras para análisis químico [n° de muestras]**", min_value=0, step=1, value=0, key="muestras_cantidad")
        with col_mue2:
            factor_complejidad_muestras = st.number_input("**Factor complejidad**", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="factor_complejidad_muestras")
        
        # Medición de napa con factor de complejidad
        col_poz1, col_poz2 = st.columns([2, 1])
        with col_poz1:
            pozometro_cantidad = st.number_input("**Medición de napa con pozómetro [n° de muestras]**", min_value=0, step=1, value=0, key="pozometro_cantidad")
        with col_poz2:
            factor_complejidad_pozometro = st.number_input("**Factor complejidad**", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="factor_complejidad_pozometro")
        
        acreditacion_eh = acreditacion_horas * COSTO_UNITARIO_ACREDITACION_E * num_especialistas_terreno * (1 if terreno_e else 0)
        acreditacion_jeh = acreditacion_horas * COSTO_UNITARIO_ACREDITACION_JE * (1 if terreno_je else 0)
        acreditacion_geh = acreditacion_horas * COSTO_UNITARIO_ACREDITACION_GE * (1 if terreno_ge else 0)
        
        muestras_eh = math.ceil(muestras_cantidad * COSTO_UNITARIO_MUESTRAS_E * factor_complejidad_muestras * (1 if terreno_e else 0))
        muestras_jeh = math.ceil(muestras_cantidad * COSTO_UNITARIO_MUESTRAS_JE * factor_complejidad_muestras * (1 if terreno_je else 0))
        muestras_geh = math.ceil(muestras_cantidad * COSTO_UNITARIO_MUESTRAS_GE * factor_complejidad_muestras * (1 if terreno_ge else 0))
        
        pozometro_eh = math.ceil(pozometro_cantidad * COSTO_UNITARIO_POZOMETRO_E * factor_complejidad_pozometro * (1 if terreno_e else 0))
        pozometro_jeh = math.ceil(pozometro_cantidad * COSTO_UNITARIO_POZOMETRO_JE * factor_complejidad_pozometro * (1 if terreno_je else 0))
        pozometro_geh = math.ceil(pozometro_cantidad * COSTO_UNITARIO_POZOMETRO_GE * factor_complejidad_pozometro * (1 if terreno_ge else 0))

        # Cálculo total de horas de terreno incluyendo actividades específicas
        terreno_total_eh = terreno_eh + acreditacion_eh + muestras_eh + pozometro_eh
        terreno_total_jeh = terreno_jeh + acreditacion_jeh + muestras_jeh + pozometro_jeh
        terreno_total_geh = terreno_geh + acreditacion_geh + muestras_geh + pozometro_geh

    # --- SECCIÓN DE HORAS ESTIMADAS Y TOTALES ---

    st.markdown("**Horas estimadas - Terreno y actividades específicas**")
    
    # Crear DataFrame para mostrar las horas de manera organizada
    datos_terreno_tabla = {
        'Servicio': [
            'Terreno general',
            'Acreditación',
            'Toma de muestras',
            'Medición de napa'
        ],
        'Especialista': [
            terreno_eh,
            acreditacion_eh,
            muestras_eh,
            pozometro_eh
        ],
        'Jefe Especialidad': [
            terreno_jeh,
            acreditacion_jeh,
            muestras_jeh,
            pozometro_jeh
        ],
        'Gerente Especialidad': [
            terreno_geh,
            acreditacion_geh,
            muestras_geh,
            pozometro_geh
        ]
    }
    
    df_terreno = pd.DataFrame(datos_terreno_tabla)
    
    # Mostrar tabla con las horas
    st.dataframe(df_terreno, use_container_width=True)
    
    # Mostrar totales como métricas
    col_total1, col_total2, col_total3 = st.columns(3)
    with col_total1:
        st.metric("Total Especialista:", f"{terreno_total_eh} horas", delta="", delta_color="normal")
    with col_total2:
        st.metric("Total Jefe Especialidad:", f"{terreno_total_jeh} horas", delta="", delta_color="normal")
    with col_total3:
        st.metric("Total Gerente Especialidad:", f"{terreno_total_geh} horas", delta="", delta_color="normal")

# =============================================================================
# 9. INTERFAZ DE USUARIO - SECCIÓN 4: OTROS (REUNIONES, ADENDAS, CARTOGRAFÍAS)
# =============================================================================
with st.expander("📌 Otros: Reuniones, adendas y cartografías", expanded=False):
    col1 = st.columns([1])
    
    with col1[0]:
        # --- SUBSECCIÓN 4.1: REUNIONES ---
        reuniones = st.number_input("**Reuniones [n° de reuniones]**", min_value=0, step=1, value=3)
        
        reuniones_eh = reuniones * HORAS_POR_REUNION_ESPECIALISTA
        reuniones_jeh = reuniones * HORAS_POR_REUNION_JEFE
        reuniones_geh = math.ceil((reuniones / 2)) * HORAS_POR_REUNION_GERENTE

        # --- SUBSECCIÓN 4.2: ADENDAS ---
        col_ade1, col_ade2 = st.columns([2, 1])
        with col_ade1:
            adendas = st.number_input("**Adenda [n° de Adendas]**", min_value=0, step=1, value=1)
        with col_ade2:
            factor_complejidad_adenda = st.number_input("**Factor complejidad**", min_value=0.1, max_value=5.0, value=1.0, step=0.1, key="factor_complejidad_adenda")
        
        adenda_eh = math.ceil(adendas * HORAS_POR_ADENDA_ESPECIALISTA * factor_complejidad_adenda)
        adenda_jeh, adenda_geh = calcular_horas_por_estamento(adenda_eh)

        # --- SUBSECCIÓN 4.3: CARTOGRAFÍAS ---
        cartos = st.number_input("**Número de cartografías**", min_value=0, step=1, value=20)
        carto_eh = math.ceil(cartos * 0.5)

    # --- SECCIÓN DE HORAS ESTIMADAS Y TOTALES ---

    st.markdown("**Horas estimadas - Otros servicios**")
    
    # Crear DataFrame para mostrar las horas de manera organizada
    datos_otros_servicios_tabla = {
        'Servicio': [
            'Reuniones',
            'Adendas',
            'Cartografías'
        ],
        'Especialista': [
            reuniones_eh,
            adenda_eh,
            carto_eh
        ],
        'Jefe Especialidad': [
            reuniones_jeh,
            adenda_jeh,
            0
        ],
        'Gerente Especialidad': [
            reuniones_geh,
            adenda_geh,
            0
        ]
    }
    
    df_otros_servicios = pd.DataFrame(datos_otros_servicios_tabla)
    
    # Mostrar tabla con las horas
    st.dataframe(df_otros_servicios, use_container_width=True)
    
    # Calcular y mostrar totales por estamento
    total_otros_servicios_e = sum([
        reuniones_eh,
        adenda_eh,
        carto_eh
    ])
    total_otros_servicios_je = sum([
        reuniones_jeh,
        adenda_jeh,
        0
    ])
    total_otros_servicios_ge = sum([
        reuniones_geh,
        adenda_geh,
        0
    ])
    
    # Mostrar totales como métricas
    col_total1, col_total2, col_total3 = st.columns(3)
    with col_total1:
        st.metric("Total Especialista:", f"{total_otros_servicios_e} horas", delta="", delta_color="normal")
    with col_total2:
        st.metric("Total Jefe Especialidad:", f"{total_otros_servicios_je} horas", delta="", delta_color="normal")
    with col_total3:
        st.metric("Total Gerente Especialidad:", f"{total_otros_servicios_ge} horas", delta="", delta_color="normal")

# =============================================================================
# 9. INTERFAZ DE USUARIO - SECCIÓN 4: RESULTADOS TOTALES Y COSTOS
# =============================================================================
with st.expander("📊 Resultados Totales y Costos", expanded=False):
    
    # --- CÁLCULO DE TOTALES DE HORAS ---
    # Cálculo total de horas de glaciares
    glaciares_total_eh = (datos_glaciares['horas_delimitacion_ai_e'] + 
                          datos_glaciares['horas_generacion_info_e'] + 
                          datos_glaciares['horas_revision_inventarios_e'] + 
                          datos_glaciares['horas_analisis_ecc_e'])
    glaciares_total_jeh = (datos_glaciares['horas_delimitacion_ai_je'] + 
                           datos_glaciares['horas_generacion_info_je'] + 
                           datos_glaciares['horas_revision_inventarios_je'] + 
                           datos_glaciares['horas_analisis_ecc_je'])
    glaciares_total_geh = (datos_glaciares['horas_delimitacion_ai_ge'] + 
                           datos_glaciares['horas_generacion_info_ge'] + 
                           datos_glaciares['horas_revision_inventarios_ge'] + 
                           datos_glaciares['horas_analisis_ecc_ge'])

    # Calcular totales agrupados
    calidad_total_e = (datos_calidad['horas_calidad_delimitacion_ai_e'] + 
                      datos_calidad['horas_calidad_hidroquimica_e'] + 
                      datos_calidad['horas_calidad_caracterizacion_e'] + 
                      datos_calidad['horas_calidad_analisis_ecc_e'])
    calidad_total_je = (datos_calidad['horas_calidad_delimitacion_ai_je'] + 
                       datos_calidad['horas_calidad_hidroquimica_je'] + 
                       datos_calidad['horas_calidad_caracterizacion_je'] + 
                       datos_calidad['horas_calidad_analisis_ecc_je'])
    calidad_total_ge = (datos_calidad['horas_calidad_delimitacion_ai_ge'] + 
                       datos_calidad['horas_calidad_hidroquimica_ge'] + 
                       datos_calidad['horas_calidad_caracterizacion_ge'] + 
                       datos_calidad['horas_calidad_analisis_ecc_ge'])
    
    terreno_actividades_e = terreno_total_eh
    terreno_actividades_je = terreno_total_jeh
    terreno_actividades_ge = terreno_total_geh
    
    otros_e = reuniones_eh + adenda_eh + carto_eh
    otros_je = reuniones_jeh + adenda_jeh
    otros_ge = reuniones_geh + adenda_geh

    total_eh = sum([
        datos_hidrologia['total_hidrologia_e'],
        datos_hidrogeologia['total_hidro_e'],
        calidad_total_e,
        glaciares_total_eh,
        datos_otros['horas_revision_numerico_e'],
        datos_otros['horas_revision_conceptual_e'],
        datos_otros['horas_pat_barrera_e'],
        datos_otros['horas_desarrollo_conceptual_e'],
        terreno_actividades_e,
        otros_e
    ])
    total_jeh = sum([
        datos_hidrologia['total_hidrologia_je'],
        datos_hidrogeologia['total_hidro_je'],
        calidad_total_je,
        glaciares_total_jeh,
        datos_otros['horas_revision_numerico_je'],
        datos_otros['horas_revision_conceptual_je'],
        datos_otros['horas_pat_barrera_je'],
        datos_otros['horas_desarrollo_conceptual_je'],
        terreno_actividades_je,
        otros_je
    ])
    total_geh = sum([
        datos_hidrologia['total_hidrologia_ge'],
        datos_hidrogeologia['total_hidro_ge'],
        calidad_total_ge,
        glaciares_total_geh,
        datos_otros['horas_revision_numerico_ge'],
        datos_otros['horas_revision_conceptual_ge'],
        datos_otros['horas_pat_barrera_ge'],
        datos_otros['horas_desarrollo_conceptual_ge'],
        terreno_actividades_ge,
        otros_ge
    ])

    # --- MOSTRAR HORAS COMO MÉTRICAS ---
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Especialista:", f"{total_eh} horas", delta="", delta_color="normal")
    with col2:
        st.metric("Jefe Especialidad:", f"{total_jeh} horas", delta="", delta_color="normal")
    with col3:
        st.metric("Gerente Especialidad:", f"{int(total_geh)} horas", delta="", delta_color="normal")

    # --- GRÁFICO CON PLOTLY INTERACTIVO ---

    categorias = [
        "Hidrología", 
        "Hidrogeología", 
        "Calidad de Aguas",
        "Glaciares",
        "Revisión de modelo numérico",
        "Revisión de modelo conceptual",
        "Desarrollo/Revisión de plan de alerta temprana (PAT)",
        "Desarrollo de modelo conceptual",
        "Terreno y actividades específicas",
        "Otros: Reuniones, adendas y cartografías"
    ]

    horas_e = [
        datos_hidrologia['total_hidrologia_e'],
        datos_hidrogeologia['total_hidro_e'],
        calidad_total_e,
        glaciares_total_eh,
        datos_otros['horas_revision_numerico_e'],
        datos_otros['horas_revision_conceptual_e'],
        datos_otros['horas_pat_barrera_e'],
        datos_otros['horas_desarrollo_conceptual_e'],
        terreno_actividades_e,
        otros_e
    ]
    horas_je = [
        datos_hidrologia['total_hidrologia_je'],
        datos_hidrogeologia['total_hidro_je'],
        calidad_total_je,
        glaciares_total_jeh,
        datos_otros['horas_revision_numerico_je'],
        datos_otros['horas_revision_conceptual_je'],
        datos_otros['horas_pat_barrera_je'],
        datos_otros['horas_desarrollo_conceptual_je'],
        terreno_actividades_je,
        otros_je
    ]
    horas_ge = [
        datos_hidrologia['total_hidrologia_ge'],
        datos_hidrogeologia['total_hidro_ge'],
        calidad_total_ge,
        glaciares_total_geh,
        datos_otros['horas_revision_numerico_ge'],
        datos_otros['horas_revision_conceptual_ge'],
        datos_otros['horas_pat_barrera_ge'],
        datos_otros['horas_desarrollo_conceptual_ge'],
        terreno_actividades_ge,
        otros_ge
    ]

    df_plotly = pd.DataFrame({
        "Actividad": categorias * 3,
        "Horas": horas_e + horas_je + horas_ge,
        "Estamento": ["Especialista"] * 10 + ["Jefe Especialidad"] * 10 + ["Gerente Especialidad"] * 10
    })

    fig = px.bar(
        df_plotly,
        x="Actividad",
        y="Horas",
        color="Estamento",
        barmode="stack",
        height=450,
        title="Distribución de Horas por Estamento y Actividad"
    )
    st.plotly_chart(fig, use_container_width=True)

    # --- TARIFAS Y CÁLCULO DE COSTOS ---
    colr1, colr2, colr3 = st.columns(3)
    with colr1:
        br_e = st.number_input("BR Especialista (UF/h)", value=0.75)
    with colr2:
        br_je = st.number_input("BR Jefe Especialidad (UF/h)", value=1.2)
    with colr3:
        br_ge = st.number_input("BR Gerente Especialidad (UF/h)", value=1.5)

    # Definir porcentaje de utilidad
    utilidad_pct = st.slider("Utilidad definida (%)", min_value=0, max_value=100, value=0)

    # Cálculo de costos
    sin_utilidad, total_final = calcular_costos(total_eh, total_jeh, total_geh, br_e, br_je, br_ge, utilidad_pct)

    # Mostrar resultados de costos
    colf1, colf2 = st.columns(2)
    with colf1:
        st.metric("💰 Total sin utilidad", f"{math.ceil(sin_utilidad)} UF", delta="", delta_color="normal")
    with colf2:
        st.metric(f"📈 Total con utilidad ({utilidad_pct}%)", f"{total_final} UF", delta="", delta_color="normal")

# =============================================================================
# 10. FUNCIÓN PARA GENERAR DOCUMENTO WORD
# =============================================================================
def reemplazar_campos_docx(ruta_entrada, ruta_salida, reemplazos):
    """
    Función que reemplaza marcadores en un documento Word con valores específicos.
    
    Args:
        ruta_entrada: Ruta al archivo Word plantilla
        ruta_salida: Ruta donde guardar el archivo generado
        reemplazos: Diccionario con marcadores y valores a reemplazar
    """
    doc = Document(ruta_entrada)

    def reemplazar_en_parrafos(parrafos):
        """Reemplaza marcadores en párrafos del documento."""
        for p in parrafos:
            texto_original = "".join([r.text for r in p.runs])
            texto_modificado = texto_original
            for key, val in reemplazos.items():
                marcador = f"{{{{{key}}}}}"
                texto_modificado = texto_modificado.replace(marcador, str(val))

            if texto_modificado != texto_original:
                # Asignar texto completo al primer run, vaciar el resto
                if p.runs:
                    p.runs[0].text = texto_modificado
                    for r in p.runs[1:]:
                        r.text = ""

    def reemplazar_en_tablas(tablas):
        """Reemplaza marcadores en tablas del documento."""
        for tabla in tablas:
            for fila in tabla.rows:
                for celda in fila.cells:
                    reemplazar_en_parrafos(celda.paragraphs)

    # Aplicar reemplazos en párrafos y tablas del documento
    reemplazar_en_parrafos(doc.paragraphs)
    reemplazar_en_tablas(doc.tables)

    # Aplicar reemplazos en headers y footers
    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            try:
                reemplazar_en_parrafos(header.paragraphs)
                reemplazar_en_tablas(header.tables)
            except:
                pass
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            try:
                reemplazar_en_parrafos(footer.paragraphs)
                reemplazar_en_tablas(footer.tables)
            except:
                pass

    doc.save(ruta_salida)

# =============================================================================
# 11. DICCIONARIO DE REEMPLAZOS PARA LA PLANTILLA WORD
# =============================================================================
reemplazos = {
    # --- Información general del proyecto ---
    "codigo": datos_generales['codigo'],
    "fecha": datos_generales['fecha'].strftime('%d/%m/%Y'),
    "cliente": datos_generales['cliente'],
    "estudio": datos_generales['estudio'],
    "nombre": datos_generales['nombre'],
    "version": datos_generales['version'],
    "region": datos_generales['region'],
    "comuna": datos_generales['comuna'],
    "componente": "Recurso Hídrico",
    "descripcion": datos_generales['descripcion'],
    "objetivos": datos_generales['objetivos'],

    # --- Reuniones ---
    "reuniones": reuniones,
    "reuniones_eh": reuniones_eh,
    "reuniones_jeh": reuniones_jeh,
    "reuniones_geh": reuniones_geh,

    # --- Terreno ---
    "terreno_dias": terreno_dias,
    "num_especialistas_terreno": num_especialistas_terreno,
    "terreno_e": terreno_e,
    "terreno_je": terreno_je,
    "terreno_ge": terreno_ge,
    "terreno_eh": terreno_eh,
    "terreno_jeh": terreno_jeh,
    "terreno_geh": terreno_geh,
    "terreno_total_eh": terreno_total_eh,
    "terreno_total_jeh": terreno_total_jeh,
    "terreno_total_geh": terreno_total_geh,

    # --- Actividades específicas de terreno ---
    "acreditacion_horas": acreditacion_horas,
    "acreditacion_eh": acreditacion_eh,
    "acreditacion_jeh": acreditacion_jeh,
    "acreditacion_geh": acreditacion_geh,
    
    "muestras_cantidad": muestras_cantidad,
    "muestras_eh": muestras_eh,
    "muestras_jeh": muestras_jeh,
    "muestras_geh": muestras_geh,
    
    "pozometro_cantidad": pozometro_cantidad,
    "pozometro_eh": pozometro_eh,
    "pozometro_jeh": pozometro_jeh,
    "pozometro_geh": pozometro_geh,

    # --- Adendas ---
    "adendas": adendas,
    "adenda_eh": adenda_eh,
    "adenda_jeh": adenda_jeh,
    "adenda_geh": adenda_geh,

    # --- Cartografías ---
    "cartos": cartos,
    "carto_eh": carto_eh,

    # --- Hidrología ---
    "hidrologia_incluye": "Sí" if datos_hidrologia['total_hidrologia_e'] > 0 else "No",
    "hidrologia_eh": datos_hidrologia['total_hidrologia_e'],
    "hidrologia_jeh": datos_hidrologia['total_hidrologia_je'],
    "hidrologia_geh": datos_hidrologia['total_hidrologia_ge'],

    # --- Hidrogeología ---
    "hidrogeologia_incluye": "Sí" if datos_hidrogeologia['total_hidro_e'] > 0 else "No",
    "hidrogeologia_eh": datos_hidrogeologia['total_hidro_e'],
    "hidrogeologia_jeh": datos_hidrogeologia['total_hidro_je'],
    "hidrogeologia_geh": datos_hidrogeologia['total_hidro_ge'],

    # --- Calidad de Aguas ---
    "calidad_incluye": datos_calidad['incluye_calidad_delimitacion_ai'],
    "calidad_eh": datos_calidad['horas_calidad_delimitacion_ai_e'],
    "calidad_jeh": datos_calidad['horas_calidad_delimitacion_ai_je'],
    "calidad_geh": datos_calidad['horas_calidad_delimitacion_ai_ge'],

    "calidad_hidroquimica_incluye": datos_calidad['incluye_calidad_hidroquimica'],
    "calidad_hidroquimica_eh": datos_calidad['horas_calidad_hidroquimica_e'],
    "calidad_hidroquimica_jeh": datos_calidad['horas_calidad_hidroquimica_je'],
    "calidad_hidroquimica_geh": datos_calidad['horas_calidad_hidroquimica_ge'],

    "calidad_caracterizacion_incluye": datos_calidad['incluye_calidad_caracterizacion'],
    "calidad_caracterizacion_eh": datos_calidad['horas_calidad_caracterizacion_e'],
    "calidad_caracterizacion_jeh": datos_calidad['horas_calidad_caracterizacion_je'],
    "calidad_caracterizacion_geh": datos_calidad['horas_calidad_caracterizacion_ge'],

    "calidad_ecc_incluye": datos_calidad['incluye_calidad_analisis_ecc'],
    "calidad_ecc_eh": datos_calidad['horas_calidad_analisis_ecc_e'],
    "calidad_ecc_jeh": datos_calidad['horas_calidad_analisis_ecc_je'],
    "calidad_ecc_geh": datos_calidad['horas_calidad_analisis_ecc_ge'],

    # --- Glaciares ---
    "glaciares_incluye": datos_glaciares['incluye_delimitacion_ai'],
    "glaciares_eh": glaciares_total_eh,
    "glaciares_jeh": glaciares_total_jeh,
    "glaciares_geh": glaciares_total_geh,

    # --- Servicios específicos de glaciares ---
    "glaciares_delimitacion_incluye": datos_glaciares['incluye_delimitacion_ai'],
    "glaciares_delimitacion_eh": datos_glaciares['horas_delimitacion_ai_e'],
    "glaciares_delimitacion_jeh": datos_glaciares['horas_delimitacion_ai_je'],
    "glaciares_delimitacion_geh": datos_glaciares['horas_delimitacion_ai_ge'],

    "glaciares_generacion_incluye": datos_glaciares['incluye_generacion_info'],
    "glaciares_generacion_eh": datos_glaciares['horas_generacion_info_e'],
    "glaciares_generacion_jeh": datos_glaciares['horas_generacion_info_je'],
    "glaciares_generacion_geh": datos_glaciares['horas_generacion_info_ge'],

    "glaciares_revision_incluye": datos_glaciares['incluye_revision_inventarios'],
    "glaciares_revision_eh": datos_glaciares['horas_revision_inventarios_e'],
    "glaciares_revision_jeh": datos_glaciares['horas_revision_inventarios_je'],
    "glaciares_revision_geh": datos_glaciares['horas_revision_inventarios_ge'],

    "glaciares_ecc_incluye": datos_glaciares['incluye_analisis_ecc'],
    "glaciares_ecc_eh": datos_glaciares['horas_analisis_ecc_e'],
    "glaciares_ecc_jeh": datos_glaciares['horas_analisis_ecc_je'],
    "glaciares_ecc_geh": datos_glaciares['horas_analisis_ecc_ge'],

    # --- Otros Servicios ---
    "otros_incluye": datos_otros['incluye_revision_numerico'],
    "otros_eh": datos_otros['horas_revision_numerico_e'],
    "otros_jeh": datos_otros['horas_revision_numerico_je'],
    "otros_geh": datos_otros['horas_revision_numerico_ge'],

    # --- Revisión modelos numérico ---
    "revision_numerico_incluye": datos_otros['incluye_revision_numerico'],
    "revision_numerico_eh": datos_otros['horas_revision_numerico_e'],
    "revision_numerico_jeh": datos_otros['horas_revision_numerico_je'],
    "revision_numerico_geh": datos_otros['horas_revision_numerico_ge'],

    # --- Revisión modelos conceptual ---
    "revision_conceptual_incluye": datos_otros['incluye_revision_conceptual'],
    "revision_conceptual_eh": datos_otros['horas_revision_conceptual_e'],
    "revision_conceptual_jeh": datos_otros['horas_revision_conceptual_je'],
    "revision_conceptual_geh": datos_otros['horas_revision_conceptual_ge'],

    # --- Revisión PAT y/o Barrera hidráulica ---
    "pat_barrera_incluye": datos_otros['incluye_pat_barrera'],
    "pat_barrera_eh": datos_otros['horas_pat_barrera_e'],
    "pat_barrera_jeh": datos_otros['horas_pat_barrera_je'],
    "pat_barrera_geh": datos_otros['horas_pat_barrera_ge'],

    # --- Desarrollo de modelos conceptual ---
    "desarrollo_conceptual_incluye": datos_otros['incluye_desarrollo_conceptual'],
    "desarrollo_conceptual_eh": datos_otros['horas_desarrollo_conceptual_e'],
    "desarrollo_conceptual_jeh": datos_otros['horas_desarrollo_conceptual_je'],
    "desarrollo_conceptual_geh": datos_otros['horas_desarrollo_conceptual_ge'],

    # --- Totales y costos ---
    "total_eh": total_eh,
    "total_jeh": total_jeh,
    "total_geh": total_geh,
    "br_e": br_e,
    "br_je": br_je,
    "br_ge": br_ge,
    "sin_utilidad": round(sin_utilidad, 1),
    "utilidad_pct": utilidad_pct,
    "total_final": total_final
}

# =============================================================================
# 12. BOTÓN PARA GENERAR Y DESCARGAR DOCUMENTO
# =============================================================================
if RUTA_PLANTILLA.exists():
    if st.button("📄 Generar documento"):
        # Generar Word en memoria
        tmp_word = io.BytesIO()
        reemplazar_campos_docx(str(RUTA_PLANTILLA), tmp_word, reemplazos)
        tmp_word.seek(0)
        nombre_archivo = f"Propuesta_RecursoHidrico_{datos_generales['codigo']}_{datos_generales['version']}.docx"
        st.session_state['word_bytes'] = tmp_word.getvalue()
        st.session_state['word_name'] = nombre_archivo

        # Generar Excel en memoria (si existe la plantilla)
        if RUTA_PLANTILLA_2.exists():
            tmp_excel = io.BytesIO()
            reemplazar_campos_excel(str(RUTA_PLANTILLA_2), tmp_excel, reemplazos)
            tmp_excel.seek(0)
            nombre_archivo_excel = f"Propuesta_RecursoHidrico_{datos_generales['codigo']}_{datos_generales['version']}.xlsx"
            st.session_state['excel_bytes'] = tmp_excel.getvalue()
            st.session_state['excel_name'] = nombre_archivo_excel
        else:
            st.session_state['excel_bytes'] = None
            st.session_state['excel_name'] = None

# Mostrar los botones de descarga si los archivos están en session_state
if st.session_state.get('word_bytes'):
    st.download_button(
        label="📝 Descargar informe Word",
        data=st.session_state['word_bytes'],
        file_name=st.session_state['word_name'],
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
if st.session_state.get('excel_bytes'):
    st.download_button(
        label="📊 Descargar informe Excel",
        data=st.session_state['excel_bytes'],
        file_name=st.session_state['excel_name'],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
elif RUTA_PLANTILLA.exists() and not RUTA_PLANTILLA_2.exists():
    st.error(f"❌ No se encontró la plantilla Excel en: {RUTA_PLANTILLA_2}")
elif not RUTA_PLANTILLA.exists():
    st.error(f"❌ No se encontró la plantilla en: {RUTA_PLANTILLA}")

# =============================================================================
# FIN DEL CÓDIGO
# ============================================================================= 