# === propuestas.py ===
import streamlit as st
from streamlit import runtime

# --- Configuración general de la app ---
st.set_page_config(
    page_title="Generador de Propuestas MyMA",
    page_icon="📝",
    layout="wide"
)

# --- Mostrar logo en sidebar ---
with st.sidebar:
    st.logo("00inicio/MyMA lab.png", icon_image="00inicio/MyMA lab.png")

# --- Definición de páginas ---
inicio = st.Page("00inicio/00inicio.py", title="🏠 INICIO")

# --- PROPUESTAS ---
propuesta_aire = st.Page("01_propuestasAire.py", title="🌬️ Calidad del Aire")
propuesta_paisaje = st.Page("02_propuestaPaisaje.py", title="🌄 Paisaje")
propuesta_turismo = st.Page("03_propuestaTurismo.py", title="🧭 Turismo")
propuesta_Usosterritorio = st.Page("04_propuestaUsosdelTerritorio.py", title="🗺️ Usos del Territorio")
propuesta_recurso_hidrico = st.Page("05_propuestasRecursoHidrico.py", title="💧 Recurso Hídrico")

# --- Navegación principal ---
page = st.navigation(
    {
        "": [inicio],
        "🧾 PROPUESTAS DISPONIBLES": [
            propuesta_aire,
            propuesta_paisaje,
            propuesta_turismo,
            propuesta_Usosterritorio,
            propuesta_recurso_hidrico
        ]
    }
)

page.run()

# --- Pie de página fijo estilo "Built with Streamlit" ---
st.markdown("""
    <style>
    .myma-footer {
        position: fixed;
        left: 1rem;
        bottom: 0.5rem;
        font-size: 11px;
        color: gray;
        z-index: 100;
    }
    </style>
    <div class="myma-footer">
        Desarrollado por MyMA Lab 🤖<br>
        © 2025 Todos los derechos reservados.
    </div>
""", unsafe_allow_html=True)
