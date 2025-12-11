# =============================================================================
# APLICACIÓN STREAMLIT: GENERADOR DE PROPUESTAS DE PAISAJE
# =============================================================================
# 
# DESCRIPCIÓN: Esta aplicación genera propuestas automáticas para estudios
# de paisaje, calculando horas estimadas y costos para diferentes
# especialidades (Especialista, Jefe, Gerente).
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

# =============================================================================
# 2. CONFIGURACIÓN DE RUTAS Y CONSTANTES
# =============================================================================
# Obtener el directorio base del proyecto (donde está propuestas.py)
BASE_DIR = Path(__file__).resolve().parent
RUTA_COMUNAS = BASE_DIR / "input" / "IDComunas.csv"
RUTA_PLANTILLA = BASE_DIR / "input" / "PPT_Tipo_Paisaje.docx"
RUTA_PLANTILLA_2 = BASE_DIR / "input" / "PPT_Tipo_Paisaje.xlsx"

# Constantes de tarifas planas
TARIFA_PLANA_INFORME_VALOR_PAISAJISTICO = 40
TARIFA_PLANA_INFORME_FOTOMONTAJES = 8
HORAS_POR_FOTOMONTAJE = 3
HORAS_POR_REUNION_ESPECIALISTA = 2
HORAS_POR_REUNION_JEFE = 1
HORAS_POR_REUNION_GERENTE = 1
HORAS_POR_DIA_TERRENO = 10
HORAS_POR_ADENDA_ESPECIALISTA = 20

# Porcentajes de participación por estamento
PORCENTAJE_JEFE_ESPECIALISTA = 0.1
PORCENTAJE_GERENTE_ESPECIALISTA = 0.01
PORCENTAJE_JEFE_INFORME_FOTOMONTAJES = 0.1
PORCENTAJE_GERENTE_INFORME_FOTOMONTAJES = 0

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
def reemplazar_campos_excel(ruta_entrada, ruta_salida, reemplazos):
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
            codigo = st.text_input("Código de proyecto", placeholder="Ej: MY-XXX-2025")
            fecha = st.date_input("Fecha", value=date.today())
        with col2:
            cliente = st.text_input("Cliente", value="Cliente")
            estudio = st.selectbox("Tipo de estudio", ["DIA", "EIA", "API", "Asesoría", "Adenda"])

        # --- Nombre y versión del estudio ---
        col_nombre, col_version = st.columns([3, 1])
        with col_nombre:
            nombre = st.text_input("Nombre del estudio",placeholder="Ej: Evaluación ambiental del expanción del rajo sur")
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
        "Objetivos específicos del proyecto",
        height=200,
        value=
        "Caracterizar el valor paisajístico del área de estudio\n"
        "Definir el área de influencia del componente paisaje\n"
        "Evaluar el impacto sobre el paisaje mediante el desarrollo de fotomontajes")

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

def interfaz_fotomontajes_y_informes():
    """Interfaz para fotomontajes e informes."""
    with st.expander("🖼️ Informe Valor Paisajístico y Fotomontajes", expanded=False):
        col1, col2 = st.columns([1.5, 2])
        
        with col1:
            # --- FACTOR DE COMPLEJIDAD ---
            factor_complejidad = st.number_input("Factor de complejidad (Informe Valor Paisajístico)", min_value=0.1, max_value=5.0, value=1.0, step=0.1)
            # --- INFORME VALOR PAISAJÍSTICO ---
            incluye_informe_valor_paisajistico = st.radio("¿Incluye informe Valor Paisajístico?", options=["Sí", "No"], index=0)
            if incluye_informe_valor_paisajistico == "Sí":
                horas_informe_valor_paisajistico_especialista = math.ceil(TARIFA_PLANA_INFORME_VALOR_PAISAJISTICO * factor_complejidad)
                horas_informe_valor_paisajistico_jefe, horas_informe_valor_paisajistico_gerente = calcular_horas_por_estamento(horas_informe_valor_paisajistico_especialista)
            else:
                horas_informe_valor_paisajistico_especialista = 0
                horas_informe_valor_paisajistico_jefe = 0
                horas_informe_valor_paisajistico_gerente = 0

            # --- FOTOMONTAJES ---
            incluye_fotomontajes = st.radio("¿Incluye fotomontajes?", options=["Sí", "No"], index=0)
            factor_fotomontajes = 1 if incluye_fotomontajes == "Sí" else 0
            
            if incluye_fotomontajes == "Sí":
                cantidad_fotomontajes = st.number_input("N° de fotomontajes", min_value=1, step=1, value=3)
                incluye_informe_fotomontajes = st.radio("¿Incluye informe de fotomontajes?", options=["Sí", "No"], index=1)
                if incluye_informe_fotomontajes == "Sí":
                    horas_informe_fotomontajes_especialista = TARIFA_PLANA_INFORME_FOTOMONTAJES
                    horas_informe_fotomontajes_jefe, horas_informe_fotomontajes_gerente = calcular_horas_por_estamento(
                        horas_informe_fotomontajes_especialista, 
                        PORCENTAJE_JEFE_INFORME_FOTOMONTAJES, 
                        PORCENTAJE_GERENTE_INFORME_FOTOMONTAJES
                    )
                else:
                    horas_informe_fotomontajes_especialista = 0
                    horas_informe_fotomontajes_jefe = 0
                    horas_informe_fotomontajes_gerente = 0
            else:
                cantidad_fotomontajes = 0
                incluye_informe_fotomontajes = "No"
                horas_informe_fotomontajes_especialista = 0
                horas_informe_fotomontajes_jefe = 0
                horas_informe_fotomontajes_gerente = 0
                
            # Cálculo de horas de elaboración de fotomontajes
            horas_elaboracion_fotomontajes_especialista = math.ceil(cantidad_fotomontajes * HORAS_POR_FOTOMONTAJE)
            horas_elaboracion_fotomontajes_jefe, horas_elaboracion_fotomontajes_gerente = calcular_horas_por_estamento(horas_elaboracion_fotomontajes_especialista)

        with col2:
            st.markdown("**Informe Valor Paisajístico:**")
            st.markdown(f"- Especialistas (h): `{horas_informe_valor_paisajistico_especialista}`")
            st.markdown(f"- Jefe de especialidad (h): `{horas_informe_valor_paisajistico_jefe}`")
            st.markdown(f"- Gerente de Especialistas (h): `{horas_informe_valor_paisajistico_gerente}`")
            st.markdown("**Fotomontajes:**")
            st.markdown(f"- Fotomontajes requeridos: `{cantidad_fotomontajes}` imágenes")
            st.markdown(f"- Especialistas (h): `{horas_elaboracion_fotomontajes_especialista}`")
            st.markdown(f"- Jefe de especialidad (h): `{horas_elaboracion_fotomontajes_jefe}`")
            st.markdown(f"- Gerente de Especialistas (h): `{horas_elaboracion_fotomontajes_gerente}`")
            st.markdown("**Informe de fotomontajes:**")
            st.markdown(f"- Especialistas (h)*: `{horas_informe_fotomontajes_especialista}`")
            st.markdown(f"- Jefe de especialidad (h): `{horas_informe_fotomontajes_jefe}`")
            st.markdown(f"- Gerente de Especialistas (h): `{horas_informe_fotomontajes_gerente}`")
    
    return {
        'incluye_informe_valor_paisajistico': incluye_informe_valor_paisajistico,
        'horas_informe_valor_paisajistico_especialista': horas_informe_valor_paisajistico_especialista,
        'horas_informe_valor_paisajistico_jefe': horas_informe_valor_paisajistico_jefe,
        'horas_informe_valor_paisajistico_gerente': horas_informe_valor_paisajistico_gerente,
        'incluye_fotomontajes': incluye_fotomontajes,
        'cantidad_fotomontajes': cantidad_fotomontajes,
        'incluye_informe_fotomontajes': incluye_informe_fotomontajes,
        'horas_informe_fotomontajes_especialista': horas_informe_fotomontajes_especialista,
        'horas_informe_fotomontajes_jefe': horas_informe_fotomontajes_jefe,
        'horas_informe_fotomontajes_gerente': horas_informe_fotomontajes_gerente,
        'horas_elaboracion_fotomontajes_especialista': horas_elaboracion_fotomontajes_especialista,
        'horas_elaboracion_fotomontajes_jefe': horas_elaboracion_fotomontajes_jefe,
        'horas_elaboracion_fotomontajes_gerente': horas_elaboracion_fotomontajes_gerente
    }

# =============================================================================
# 6. INTERFAZ DE USUARIO - SECCIÓN 1: INFORMACIÓN GENERAL
# =============================================================================
datos_generales = interfaz_informacion_general(comunas_df, regiones)

# =============================================================================
# 7. INTERFAZ DE USUARIO - SECCIÓN 2: INFORME VALOR PAISAJÍSTICO Y FOTOMONTAJES
# =============================================================================
datos_fotomontajes = interfaz_fotomontajes_y_informes()

# =============================================================================
# 5. INTERFAZ DE USUARIO - SECCIÓN 2: OTROS (REUNIONES, TERRENO, ADENDAS, CARTOGRAFÍAS)
# =============================================================================
with st.expander("📌 Otros: Reuniones, terreno, adendas y cartografías", expanded=False):

    # --- SUBSECCIÓN 2.1: REUNIONES ---
    st.subheader("👥 Reuniones", divider="green")
    col1, col2 = st.columns([1.5, 2])
    with col1:
        reuniones = st.number_input("N° de reuniones", min_value=0, step=1, value=3)
        reuniones_eh = reuniones * HORAS_POR_REUNION_ESPECIALISTA
        reuniones_jeh = reuniones * HORAS_POR_REUNION_JEFE
        reuniones_geh = math.ceil((reuniones / 3)) * HORAS_POR_REUNION_GERENTE

    with col2:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{reuniones_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{reuniones_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{reuniones_geh}`")

    st.divider()

    # --- SUBSECCIÓN 2.2: TERRENO ---
    st.subheader("🌄 Campañas en terreno", divider="green")
    col3, col4 = st.columns([1.5, 2])
    with col3:
        terreno_dias = st.number_input("N° de días", min_value=0, step=1, value=1)
        terreno_e = st.selectbox("Participación E", ["Si", "No"], index=0)
        terreno_je = st.selectbox("Participación JE", ["Si", "No"], index=1)
        terreno_ge = st.selectbox("Participación GE", ["Si", "No"], index=1)
        
        # Cálculo de horas de terreno (10 horas por día)
        terreno_eh = int((HORAS_POR_DIA_TERRENO * terreno_dias) * (1 if terreno_e == "Si" else 0))
        terreno_jeh = int((HORAS_POR_DIA_TERRENO * terreno_dias) * (1 if terreno_je == "Si" else 0))
        terreno_geh = int((HORAS_POR_DIA_TERRENO * terreno_dias) * (1 if terreno_ge == "Si" else 0))

    with col4:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{terreno_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{terreno_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{terreno_geh}`")

    st.divider()

    # --- SUBSECCIÓN 2.3: ADENDAS ---
    st.subheader("📝 Adendas", divider="green")
    col5, col6 = st.columns([1.5, 2])
    with col5:
        adendas = st.number_input("N° de Adendas", min_value=0, step=1, value=1)
        adenda_eh = adendas * HORAS_POR_ADENDA_ESPECIALISTA
        adenda_jeh, adenda_geh = calcular_horas_por_estamento(adenda_eh)

    with col6:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{adenda_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{adenda_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{adenda_geh}`")

    st.divider()

    # --- SUBSECCIÓN 2.4: CARTOGRAFÍAS ---
    st.subheader("🗺️ Cartografías", divider="green")

    col7, col8 = st.columns([1.5, 2])
    with col7:
        requiere_cartos = st.radio("¿Requiere cartografías?", options=["Sí", "No"], index=0)
        factor_cartos = 1 if requiere_cartos == "Sí" else 0

        # Fórmula simplificada para cartografías de paisaje
        cartos = math.ceil(10 * factor_cartos)  # Base de 10 cartografías para estudios de paisaje
        carto_eh = math.ceil(cartos * 0.5)

    with col8:
        st.markdown(f"**Cartografías requeridas:** `{cartos}` mapas")
        st.markdown(f"**Cartografías - E(h):** `{carto_eh}` horas")

# =============================================================================
# 6. INTERFAZ DE USUARIO - SECCIÓN 3: RESULTADOS TOTALES Y COSTOS
# =============================================================================
with st.expander("📊 Resultados Totales y Costos", expanded=False):
    
    # --- CÁLCULO DE TOTALES DE HORAS ---
    total_eh = sum([
        datos_fotomontajes['horas_informe_valor_paisajistico_especialista'], 
        datos_fotomontajes['horas_elaboracion_fotomontajes_especialista'], 
        datos_fotomontajes['horas_informe_fotomontajes_especialista'], 
        reuniones_eh, terreno_eh, adenda_eh, carto_eh
    ])
    total_jeh = sum([
        datos_fotomontajes['horas_informe_valor_paisajistico_jefe'], 
        datos_fotomontajes['horas_elaboracion_fotomontajes_jefe'], 
        datos_fotomontajes['horas_informe_fotomontajes_jefe'], 
        reuniones_jeh, terreno_jeh, adenda_jeh
    ])
    total_geh = sum([
        datos_fotomontajes['horas_informe_valor_paisajistico_gerente'], 
        datos_fotomontajes['horas_elaboracion_fotomontajes_gerente'], 
        datos_fotomontajes['horas_informe_fotomontajes_gerente'], 
        reuniones_geh, terreno_geh, adenda_geh
    ])

    # --- MOSTRAR HORAS COMO MÉTRICAS ---
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Especialista:", f"{total_eh} horas", delta="", delta_color="normal")
    with col2:
        st.metric("Jefe Especialidad:", f"{total_jeh} horas", delta="", delta_color="normal")
    with col3:
        st.metric("Gerente Especialidad:", f"{total_geh} horas", delta="", delta_color="normal")

    # --- GRÁFICO CON PLOTLY INTERACTIVO ---
    categorias = [
        "Informe Valor Paisajístico", "Fotomontajes", "Informe Fotomontajes", "Reuniones", "Terreno", "Adendas", "Cartografías"
    ]

    horas_e = [datos_fotomontajes['horas_informe_valor_paisajistico_especialista'], datos_fotomontajes['horas_elaboracion_fotomontajes_especialista'], datos_fotomontajes['horas_informe_fotomontajes_especialista'], reuniones_eh, terreno_eh, adenda_eh, carto_eh]
    horas_je = [datos_fotomontajes['horas_informe_valor_paisajistico_jefe'], datos_fotomontajes['horas_elaboracion_fotomontajes_jefe'], datos_fotomontajes['horas_informe_fotomontajes_jefe'], reuniones_jeh, terreno_jeh, adenda_jeh, 0]
    horas_ge = [datos_fotomontajes['horas_informe_valor_paisajistico_gerente'], datos_fotomontajes['horas_elaboracion_fotomontajes_gerente'], datos_fotomontajes['horas_informe_fotomontajes_gerente'], reuniones_geh, terreno_geh, adenda_geh, 0]

    df_plotly = pd.DataFrame({
        "Actividad": categorias * 3,
        "Horas": horas_e + horas_je + horas_ge,
        "Estamento": ["Especialista"] * 7 + ["Jefe Especialidad"] * 7 + ["Gerente Especialidad"] * 7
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
        br_je = st.number_input("BR Jefe (UF/h)", value=1.2)
    with colr3:
        br_ge = st.number_input("BR Gerente (UF/h)", value=1.5)

    # Definir porcentaje de utilidad
    utilidad_pct = st.slider("Utilidad definida (%)", min_value=0, max_value=100, value=0)

    # Cálculo de costos
    sin_utilidad, total_final = calcular_costos(total_eh, total_jeh, total_geh, br_e, br_je, br_ge, utilidad_pct)

    # Mostrar resultados de costos
    colf1, colf2 = st.columns(2)
    with colf1:
        st.metric("💰 Total sin utilidad", f"{round(sin_utilidad)} UF", delta="", delta_color="normal")
    with colf2:
        st.metric(f"📈 Total con utilidad ({utilidad_pct}%)", f"{total_final} UF", delta="", delta_color="normal")

# =============================================================================
# 7. FUNCIÓN PARA GENERAR DOCUMENTO WORD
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
# 8. DICCIONARIO DE REEMPLAZOS PARA LA PLANTILLA WORD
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
    "descripcion": datos_generales['descripcion'],
    "componente": "Valor Paisajístico",
    'objetivos': datos_generales['objetivos'],  

    # --- Reuniones ---
    "reuniones": reuniones,
    "reuniones_eh": reuniones_eh,
    "reuniones_jeh": reuniones_jeh,
    "reuniones_geh": reuniones_geh,

    # --- Terreno ---
    "terreno_dias": terreno_dias,
    "terreno_e": terreno_e,
    "terreno_je": terreno_je,
    "terreno_ge": terreno_ge,
    "terreno_eh": terreno_eh,
    "terreno_jeh": terreno_jeh,
    "terreno_geh": terreno_geh,

    # --- Adendas ---
    "adendas": adendas,
    "adenda_eh": adenda_eh,
    "adenda_jeh": adenda_jeh,
    "adenda_geh": adenda_geh,

    # --- Cartografías {{}} ---
    "cartos": cartos,
    "carto_eh": carto_eh,

    # --- Fotomontajes ---
    "incluye_fotomontajes": datos_fotomontajes['incluye_fotomontajes'],
    "incluye_informe_fotomontajes": datos_fotomontajes['incluye_informe_fotomontajes'],
    "fotomontajes": datos_fotomontajes['cantidad_fotomontajes'],
    "fotomontaje_eh": datos_fotomontajes['horas_elaboracion_fotomontajes_especialista'],
    "fotomontaje_jeh": datos_fotomontajes['horas_elaboracion_fotomontajes_jefe'],
    "fotomontaje_geh": datos_fotomontajes['horas_elaboracion_fotomontajes_gerente'],

    # --- Informe Valor Paisajístico ---
    "informe_valor_paisajistico": datos_fotomontajes['incluye_informe_valor_paisajistico'],
    "informe_eh": datos_fotomontajes['horas_informe_valor_paisajistico_especialista'],
    "informe_jeh": datos_fotomontajes['horas_informe_valor_paisajistico_jefe'],
    "informe_geh": datos_fotomontajes['horas_informe_valor_paisajistico_gerente'],

    # --- Totales y costos ---
    "total_eh": total_eh,
    "total_jeh": total_jeh,
    "total_geh": total_geh,
    "br_e": br_e,
    "br_je": br_je,
    "br_ge": br_ge,
    "sin_utilidad": round(sin_utilidad, 1),
    "utilidad_pct": utilidad_pct,
    "total_final": total_final,

    # --- Informe Fotomontajes ---
    "informe_f_eh": datos_fotomontajes['horas_informe_fotomontajes_especialista'],
    "informe_f_jeh": datos_fotomontajes['horas_informe_fotomontajes_jefe'],
    "informe_f_geh": datos_fotomontajes['horas_informe_fotomontajes_gerente']
}

# =============================================================================
# 9. BOTÓN PARA GENERAR Y DESCARGAR DOCUMENTO
# =============================================================================
if RUTA_PLANTILLA.exists():
    if st.button("📄 Generar documento"):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
            ruta_salida = tmp.name
            reemplazar_campos_docx(str(RUTA_PLANTILLA), ruta_salida, reemplazos)
            
            # Nombre dinámico del archivo generado
            nombre_archivo = f"Propuesta_Paisaje_{datos_generales['codigo']}_{datos_generales['version']}.docx"
            
            with open(ruta_salida, "rb") as file:
                st.download_button(
                    label="📝 Descargar informe Word",
                    data=file,
                    file_name=nombre_archivo,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
        # === Generar y descargar Excel si existe la plantilla Excel ===
        if RUTA_PLANTILLA_2.exists():
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_excel:
                ruta_salida_excel = tmp_excel.name
                reemplazar_campos_excel(str(RUTA_PLANTILLA_2), ruta_salida_excel, reemplazos)
                nombre_archivo_excel = f"Propuesta_Paisaje_{datos_generales['codigo']}_{datos_generales['version']}.xlsx"
                with open(ruta_salida_excel, "rb") as file_excel:
                    st.download_button(
                        label="📊 Descargar informe Excel",
                        data=file_excel,
                        file_name=nombre_archivo_excel,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
        else:
            st.error(f"❌ No se encontró la plantilla Excel en: {RUTA_PLANTILLA_2}")
else:
    st.error(f"❌ No se encontró la plantilla en: {RUTA_PLANTILLA}")

# =============================================================================
# FIN DEL CÓDIGO
# ============================================================================= 