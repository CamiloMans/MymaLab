# === FUNCIONES ===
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
import sqlite3
from openpyxl import load_workbook
import io

# === RUTAS ===
# Obtener el directorio base del proyecto (donde está propuestas.py)
BASE_DIR = Path(__file__).resolve().parent
ruta_comunas = BASE_DIR / "input" / "IDComunas.csv"
ruta_plantilla = BASE_DIR / "input" / "PPT_Tipo_Aire.docx"
ruta_plantilla_2 = BASE_DIR / "input" / "PPT_Tipo_Aire.xlsx"

# === CARGA DE COMUNAS ===
comunas_df = pd.read_csv(str(ruta_comunas), encoding='ISO-8859-1', sep=';')
regiones = sorted(comunas_df["Región"].unique())

# === MENUS ===
with st.expander("🔎 Información General", expanded=False):
    col1, col2 = st.columns(2)
    with col1:
        codigo = st.text_input("Código de proyecto", placeholder="Ej: MY-XXX-2025")
        fecha = st.date_input("Fecha", value=date.today())
    with col2:
        cliente = st.text_input("Cliente", placeholder="Cliente")
        estudio = st.selectbox("Tipo de estudio", ["DIA", "EIA", "API", "Asesoría", "Adenda"])

    col_nombre, col_version = st.columns([3, 1])
    with col_nombre:
        nombre = st.text_input("Nombre del estudio", placeholder="Ej: Evaluación ambiental del expanción del rajo sur")
    with col_version:
        version = st.selectbox("Revisión", ["RevA", "RevB", "Rev0"])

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
    value="Desarrollar una modelación meteorológica del área de estudio.\n"
          "Realizar una caracterización del clima.\n"
          "Caracterizar las condiciones meteorológicas relevantes.\n"
          "Determinar la condición basal de la calidad del aire.\n"
          "Elaborar un inventario de emisiones atmosféricas para las distintas fases del proyecto.\n"
          "Modelar y evaluar las concentraciones resultantes mediante una modelación de dispersión atmosférica."
)
    
with st.expander("📊 Inventario de emisiones", expanded=False):

    st.subheader("Gases considerados", divider="green")
    col5, col6 = st.columns(2)
    with col5:
        ie_mp = st.selectbox("Material particulado", ["Si", "No"])
        ie_gases = st.selectbox("Gases primarios", ["Si", "No"])
    with col6:
        ie_as = st.selectbox("Arsénico", ["Si", "No"])
        ie_gei = st.selectbox("Gases de efecto invernadero", ["Si", "No"])

    ponderador = (
        (1 if ie_mp == "Si" else 0) +
        (1 if ie_as == "Si" else 0) +
        (1 if ie_gases == "Si" else 0) +
        (1 if ie_gei == "Si" else 0)
    )

    if ponderador == 4:
        resultado_ponderador = 1
    elif ponderador == 3:
        resultado_ponderador = 0.9
    elif ponderador == 2:
        resultado_ponderador = 0.8
    elif ponderador == 1:
        resultado_ponderador = 0.7
    else:
        resultado_ponderador = 0

    st.markdown(f"**Ponderador calculado:** `{resultado_ponderador}`")

    st.subheader("Escenarios por inventariar", divider="green")
    col7, col8 = st.columns(2)
    with col7:
        ie_cb = st.selectbox("**Caso Base**", ["Si", "No"])
        ie_co = st.selectbox("**Construcción**", ["Si", "No"])
        ie_o = st.selectbox("**Operación**", ["Si", "No"])
        ie_ci = st.selectbox("**Cierre**", ["Si", "No"])
    with col8:
        ie_iteraciones = st.number_input("**Iteraciones**", min_value=0, step=1, value=1)

    ie_escenarios = (
        (1 if ie_cb == "Si" else 0) +
        (1 if ie_co == "Si" else 0) +
        (1 if ie_o == "Si" else 0) +
        (1 if ie_ci == "Si" else 0) +
        ie_iteraciones
    )

    st.markdown(f"**Escenarios calculado:** `{ie_escenarios}`")

    st.subheader("Complejidad del inventario", divider="green")
    # --- FACTOR DE COMPLEJIDAD ---
    factor_complejidad = st.number_input("Factor de complejidad", min_value=0.1, max_value=5.0, value=1.0, step=0.1)
    
    # Convertir el factor de complejidad a los valores originales del sistema
    # Factor 1.0 = Media complejidad (25), escalando proporcionalmente
    factor = int(factor_complejidad * 25)

    ie_eh = int(resultado_ponderador * ie_escenarios * factor)
    je_h = int((ie_eh * 0.15) + 0.5)
    ge_h = int((ie_eh * 0.06) + 0.5)

    st.subheader("Horas estimadas", divider="red")
    st.markdown(f"**Especialista (h):** `{ie_eh}`")
    st.markdown(f"**Jefe de especialidad (h):** `{je_h}`")
    st.markdown(f"**Gerente de especialista (h):** `{ge_h}`")

with st.expander("🧪 Modelación de emisiones atmosféricas", expanded=False):
    st.subheader("Gases por modelar", divider="green")
    colm1, colm2 = st.columns(2)
    with colm1:
        me_mp = st.selectbox("Material particulado ", ["Si", "No"])
        me_as = st.selectbox("Arsénico ", ["Si", "No"], index=1)
    with colm2:
        me_gases = st.selectbox("Gases primarios ", ["Si", "No"])
        me_gei = st.selectbox("Gases de efecto invernadero ", ["Si", "No"], index=1)

    me_ponderador = (
        (1 if me_mp == "Si" else 0) +
        (1 if me_as == "Si" else 0) +
        (1 if me_gases == "Si" else 0) +
        (1 if me_gei == "Si" else 0)
    )
    if me_ponderador == 4:
        me_ponderador_gases = 1
    elif me_ponderador == 3:
        me_ponderador_gases = 0.9
    elif me_ponderador == 2:
        me_ponderador_gases = 0.8
    elif me_ponderador == 1:
        me_ponderador_gases = 0.7
    else:
        me_ponderador_gases = 0

    st.markdown(f"**Ponderador gases modelación:** `{me_ponderador_gases}`")

    st.subheader("Factor de complejidad", divider="green")
    factor_complejidad_modelacion = st.number_input("Factor de complejidad para modelación", min_value=0.1, max_value=5.0, value=1.0, step=0.1)

    st.subheader("Escenarios e iteraciones", divider="green")
    me_escenarios = st.number_input("Escenarios modelación", min_value=0, step=1, value=2)
    me_iteraciones = st.number_input("Iteraciones modelación", min_value=0, step=1, value=1)

    st.subheader("Horas estimadas", divider="red")
    # Usar el factor de complejidad específico para modelación
    # Factor 1.0 = 45 horas base (equivalente a "Media" complejidad)
    horas_base_modelacion = int(factor_complejidad_modelacion * 45)
    me_eh = math.ceil(((me_ponderador_gases * me_escenarios) + (me_iteraciones * 0.3)) * horas_base_modelacion)
    me_jeh = math.ceil(me_eh * 0.15)
    me_geh = math.ceil(me_eh * 0.05)
    st.markdown(f"**Especialista (h):** `{me_eh}`")
    st.markdown(f"**jefe de especialidad (h):** `{me_jeh}`")
    st.markdown(f"**Gerente de especialista (h):** `{me_geh}`")

with st.expander("🌬️ Modelación meteorológica", expanded=False):

    col1, col2 = st.columns([1.5, 2])
    with col1:
        wrf_tamano = st.selectbox("Tamaño de grilla", ["Sin WRF", "50 x 50", "75 x 75", "100 x 100", "150 x 150", "200 x 200"], index=1)
        wrf_puntos = st.number_input("Puntos de incertidumbre", min_value=0, step=1, value=1)

        base_wrf = {
            "Sin WRF": 0,
            "50 x 50": 27,
            "75 x 75": 44,
            "100 x 100": 75,
            "150 x 150": 135,
            "200 x 200": 270
        }
        wrf_eh = base_wrf.get(wrf_tamano, 0) + wrf_puntos * 9
        wrf_jeh = math.ceil(wrf_eh * 0.1)
        wrf_geh = math.ceil(wrf_eh * 0.01)

    with col2:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{wrf_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{wrf_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{wrf_geh}`")

with st.expander("📉 Líneas de base", expanded=False):

    # === CALIDAD DEL AIRE ===
    st.subheader("🌫️ Calidad del aire", divider="green")
    col1, col2 = st.columns([1.5, 2])
    with col1:
        lbca = st.selectbox("Parámetros evaluados", ["Sin calidad del aire",
            "1 a 2 parámetros", "2 a 5 parámetros", "5 a 10 parámetros",
            "10 a 20 parámetros", "20+ parámetros"
        ])
    lbca_eh_map = {
        "Sin calidad del aire": 0,
        "1 a 2 parámetros": 8,
        "2 a 5 parámetros": 12,
        "5 a 10 parámetros": 16,
        "10 a 20 parámetros": 30,
        "20+ parámetros": 50
    }
    lbca_eh = lbca_eh_map.get(lbca, 0)
    lbca_jeh = math.ceil(lbca_eh * 0.1)
    lbca_geh = math.ceil(lbca_eh * 0.01)

    with col2:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{lbca_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{lbca_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{lbca_geh}`")

    # === METEOROLOGÍA ===
    st.subheader("🌦️ Meteorología", divider="green")
    col3, col4 = st.columns([1.5, 2])
    with col3:
        lbmet = st.selectbox("Parámetros evaluado ", ["Sin meteorología",
            "1 a 2 parámetros", "2 a 5 parámetros", "5 a 10 parámetros",
            "10 a 20 parámetros", "20+ parámetros"
        ])
    lbmet_eh_map = {
        "Sin meteorología": 0,
        "1 a 2 parámetros": 8,
        "2 a 5 parámetros": 12,
        "5 a 10 parámetros": 16,
        "10 a 20 parámetros": 30,
        "20+ parámetros": 50
    }
    lbmet_eh = lbmet_eh_map.get(lbmet, 0)
    lbmet_jeh = math.ceil(lbmet_eh * 0.1)
    lbmet_geh = math.ceil(lbmet_eh * 0.01)

    with col4:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{lbmet_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{lbmet_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{lbmet_geh}`")

    # === CLIMA ===
    st.subheader("☁️ Clima", divider="green")
    col5, col6 = st.columns([1.5, 2])
    with col5:
        lbclima = st.selectbox("Parámetros evaluados  ", ["Sin Clima",
            "2 parámetros", "4 parámetros", "6 parámetros",
            "8 parámetros", "10+ parámetros"
        ])
    lbclima_eh_map = {
        "Sin Clima": 0,
        "2 parámetros": 4,
        "4 parámetros": 8,
        "6 parámetros": 12,
        "8 parámetros": 16,
        "10+ parámetros": 20
    }
    lbclima_eh = lbclima_eh_map.get(lbclima, 0)
    lbclima_jeh = math.ceil(lbclima_eh * 0.1)
    lbclima_geh = math.ceil(lbclima_eh * 0.01)

    with col6:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{lbclima_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{lbclima_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{lbclima_geh}`")

with st.expander("📌 Otros: Reuniones, terreno, adendas y cartografías", expanded=False):

    # === REUNIONES ===
    st.subheader("👥 Reuniones", divider="green")
    col1, col2 = st.columns([1.5, 2])
    with col1:
        reuniones = st.number_input("N° de reuniones", min_value=0, step=1, value=3)
        reuniones_eh = reuniones * 2
        reuniones_jeh = reuniones
        reuniones_geh = math.ceil((reuniones / 2))

    with col2:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{reuniones_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{reuniones_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{reuniones_geh}`")

    st.divider()

    # === TERRENO ===
    st.subheader("🌄 Campañas en terreno", divider="green")
    col3, col4 = st.columns([1.5, 2])
    with col3:
        terreno_dias = st.number_input("N° de días", min_value=0.0, step=0.5, value=0.0, format="%.1f")
        col_e1, col_e2 = st.columns(2)
        with col_e1:
            terreno_e = st.selectbox("Participación E", ["Si", "No"], index=1)
        with col_e2:
            terreno_num_e = st.number_input("N° de E", min_value=0, step=1, value=0, help="Número de especialistas que asisten a terreno")
        terreno_je = st.selectbox("Participación JE", ["Si", "No"], index=1)
        terreno_ge = st.selectbox("Participación GE", ["Si", "No"], index=1)
        terreno_eh = int((10 * terreno_dias * terreno_num_e) * (1 if terreno_e == "Si" else 0))
        terreno_jeh = int((10 * terreno_dias) * (1 if terreno_je == "Si" else 0))
        terreno_geh = int((10 * terreno_dias) * (1 if terreno_ge == "Si" else 0))

    with col4:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{terreno_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{terreno_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{terreno_geh}`")

    st.divider()

    # === ADENDAS ===
    st.subheader("📝 Adendas", divider="green")
    col5, col6 = st.columns([1.5, 2])
    with col5:
        adendas = st.number_input("N° de Adendas", min_value=0, step=1, value=2)
        adenda_eh = adendas * 40
        adenda_jeh = math.ceil(adenda_eh * 0.2)
        adenda_geh = math.ceil(adenda_eh * 0.1)

    with col6:
        st.markdown("**Horas estimadas:**")
        st.markdown(f"- **Especialistas (h)**: `{adenda_eh}`")
        st.markdown(f"- **Jefe de especialidad (h)**: `{adenda_jeh}`")
        st.markdown(f"- **Gerente de especialistas (h)**: `{adenda_geh}`")

    st.divider()

    # === CARTOGRAFÍAS ===
    st.subheader("🗺️ Cartografías", divider="green")

    col7, col8 = st.columns([1.5, 2])
    with col7:
        requiere_cartos = st.radio("¿Requiere cartografías?", options=["Sí", "No"], index=0)
        factor_cartos = 1 if requiere_cartos == "Sí" else 0

        cartos = math.ceil(0 if (ie_escenarios == 0 and me_escenarios == 0) 
                           else ((ie_escenarios + 4 + 15 * me_escenarios * resultado_ponderador) + 0.5) * factor_cartos)
        carto_eh = math.ceil(cartos * 0.5)

    with col8:
        st.markdown(f"**Cartografías requeridas:** `{cartos}` mapas")
        st.markdown(f"**Cartografías - E(h):** `{carto_eh}` horas")
        
    st.markdown(
        "La estimación del número de cartografías se basa en los escenarios definidos para los inventarios de emisiones (`IE`) "
        "y de modelación de emisiones (`ME`). La fórmula es:\n\n"
        "`N° de cartografías = IE + 4 + (15 × ME × Ponderador)`\n\n"
        "Donde:\n"
        "- `IE` = N° de escenarios inventariados\n"
        "- `ME` = N° de escenarios modelados\n"
        "- `Ponderador` = valor entre 0 y 1, según los gases considerados en la modelación"
    )

with st.expander("📊 Resultados Totales y Costos", expanded=False):
    # === CÁLCULO DE TOTALES ===
    total_eh = sum([
        ie_eh, me_eh, wrf_eh, lbca_eh, lbmet_eh, lbclima_eh,
        reuniones_eh, terreno_eh, adenda_eh, carto_eh
    ])
    total_jeh = sum([
        je_h, me_jeh, wrf_jeh, lbca_jeh, lbmet_jeh, lbclima_jeh,
        reuniones_jeh, terreno_jeh, adenda_jeh
    ])
    total_geh = sum([
        ge_h, me_geh, wrf_geh, lbca_geh, lbmet_geh, lbclima_geh,
        reuniones_geh, terreno_geh, adenda_geh
    ])

    # === MOSTRAR HORAS COMO MÉTRICAS (SIN FLECHAS) ===
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Especialista:", f"{total_eh} horas", delta="", delta_color="normal")
    with col2:
        st.metric("Jefe Especialidad:", f"{total_jeh} horas", delta="", delta_color="normal")
    with col3:
        st.metric("Gerente Especialidad:", f"{total_geh} horas", delta="", delta_color="normal")

    # === GRÁFICO CON PLOTLY INTERACTIVO ===
    categorias = [
        "Inventario", "Modelación Emisiones", "Modelación Meteorológica",
        "Línea Base CA", "Línea Base Met", "Línea Base Clima",
        "Reuniones", "Terreno", "Adendas", "Cartografías"
    ]

    horas_e = [ie_eh, me_eh, wrf_eh, lbca_eh, lbmet_eh, lbclima_eh,
               reuniones_eh, terreno_eh, adenda_eh, carto_eh]
    horas_je = [je_h, me_jeh, wrf_jeh, lbca_jeh, lbmet_jeh, lbclima_jeh,
                reuniones_jeh, terreno_jeh, adenda_jeh, 0]
    horas_ge = [ge_h, me_geh, wrf_geh, lbca_geh, lbmet_geh, lbclima_geh,
                reuniones_geh, terreno_geh, adenda_geh, 0]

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

    # === TARIFAS Y COSTOS ===
    colr1, colr2, colr3 = st.columns(3)
    with colr1:
        br_e = st.number_input("BR Especialista (UF/h)", value=0.75)
    with colr2:
        br_je = st.number_input("BR Jefe Especialidad (UF/h)", value=1.2)
    with colr3:
        br_ge = st.number_input("BR Gerente Especialidad (UF/h)", value=1.5)

    sin_utilidad = math.ceil(total_eh * br_e + total_jeh * br_je + total_geh * br_ge)
    utilidad_pct = st.slider("Utilidad definida (%)", min_value=0, max_value=100, value=0)
    total_final = math.ceil(sin_utilidad * (1 + utilidad_pct / 100))

    colf1, colf2 = st.columns(2)
    with colf1:
        st.metric("💰 Total sin utilidad", f"{math.ceil(sin_utilidad)} UF", delta="", delta_color="normal")
    with colf2:
        st.metric(f"📈 Total con utilidad ({utilidad_pct}%)", f"{total_final} UF", delta="", delta_color="normal")

# === GENERAR DOCUMENTO ===
from docx import Document

def reemplazar_campos_docx(ruta_entrada, ruta_salida, reemplazos):
    doc = Document(ruta_entrada)

    def reemplazar_en_parrafos(parrafos):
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
        for tabla in tablas:
            for fila in tabla.rows:
                for celda in fila.cells:
                    reemplazar_en_parrafos(celda.paragraphs)

    reemplazar_en_parrafos(doc.paragraphs)
    reemplazar_en_tablas(doc.tables)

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

# === FUNCIÓN PARA REEMPLAZAR CAMPOS EN EXCEL ===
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

reemplazos = {
    # Información general
    "codigo": codigo,
    "fecha": fecha.strftime('%d/%m/%Y'),
    "cliente": cliente,
    "estudio": estudio,
    "nombre": nombre,
    "version": version,
    "region": region,
    "comuna": comuna,
    "descripcion": descripcion,
    "objetivos": objetivos,

    # Inventario de emisiones
    "ie_mp": ie_mp,
    "ie_as": ie_as,
    "ie_gases": ie_gases,
    "ie_gei": ie_gei,
    "resultado_ponderador": resultado_ponderador,
    "ie_cb": ie_cb,
    "ie_co": ie_co,
    "ie_o": ie_o,
    "ie_ci": ie_ci,
    "ie_iteraciones": ie_iteraciones,
    "ie_escenarios": ie_escenarios,
    "complejidad": factor_complejidad,
    "ie_eh": ie_eh,
    "je_h": je_h,
    "ge_h": ge_h,

    # Modelación de emisiones
    "me_mp": me_mp,
    "me_as": me_as,
    "me_gases": me_gases,
    "me_gei": me_gei,
    "me_ponderador": me_ponderador_gases,
    "factor_complejidad_modelacion": factor_complejidad_modelacion,
    "me_escenarios": me_escenarios,
    "me_iteraciones": me_iteraciones,
    "me_eh": me_eh,
    "me_jeh": me_jeh,
    "me_geh": me_geh,

    # Modelación meteorológica
    "wrf_tamano": wrf_tamano,
    "wrf_puntos": wrf_puntos,
    "wrf_eh": wrf_eh,
    "wrf_jeh": wrf_jeh,
    "wrf_geh": wrf_geh,

    # Líneas de base
    "lbca": lbca,
    "lbca_eh": lbca_eh,
    "lbca_jeh": lbca_jeh,
    "lbca_geh": lbca_geh,

    "lbmet": lbmet,
    "lbmet_eh": lbmet_eh,
    "lbmet_jeh": lbmet_jeh,
    "lbmet_geh": lbmet_geh,

    "lbclima": lbclima,
    "lbclima_eh": lbclima_eh,
    "lbclima_jeh": lbclima_jeh,
    "lbclima_geh": lbclima_geh,

    # Reuniones
    "reuniones": reuniones,
    "reuniones_eh": reuniones_eh,
    "reuniones_jeh": reuniones_jeh,
    "reuniones_geh": reuniones_geh,

    # Terreno
    "terreno_dias": terreno_dias,
    "terreno_e": terreno_e,
    "terreno_num_e": terreno_num_e,
    "terreno_je": terreno_je,
    "terreno_ge": terreno_ge,
    "terreno_eh": terreno_eh,
    "terreno_jeh": terreno_jeh,
    "terreno_geh": terreno_geh,

    # Adendas
    "adendas": adendas,
    "adenda_eh": adenda_eh,
    "adenda_jeh": adenda_jeh,
    "adenda_geh": adenda_geh,

    # Cartografías
    "cartos": cartos,
    "carto_eh": carto_eh,

    # Totales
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

if ruta_plantilla.exists():
    if st.button("📄 Generar documento"):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
            ruta_salida = tmp.name
            reemplazar_campos_docx(str(ruta_plantilla), ruta_salida, reemplazos)
            
            # === Nombre dinámico del archivo ===
            nombre_archivo = f"Propuesta_Aire_{codigo}_{version}.docx"
            
            with open(ruta_salida, "rb") as file:
                st.download_button(
                    label="📝 Descargar informe Word",
                    data=file,
                    file_name=nombre_archivo,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
        # === Generar y descargar Excel si existe la plantilla Excel ===
        if ruta_plantilla_2.exists():
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_excel:
                ruta_salida_excel = tmp_excel.name
                reemplazar_campos_excel(str(ruta_plantilla_2), ruta_salida_excel, reemplazos)
                nombre_archivo_excel = f"Propuesta_Aire_{codigo}_{version}.xlsx"
                with open(ruta_salida_excel, "rb") as file_excel:
                    st.download_button(
                        label="📊 Descargar informe Excel",
                        data=file_excel,
                        file_name=nombre_archivo_excel,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
        else:
            st.error(f"❌ No se encontró la plantilla Excel en: {ruta_plantilla_2}")
else:
    st.error(f"❌ No se encontró la plantilla en: {ruta_plantilla}")