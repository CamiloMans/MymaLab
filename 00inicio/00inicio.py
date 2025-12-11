from pathlib import Path
import streamlit as st
from PIL import Image
from io import BytesIO
import base64

# === Ruta al archivo PNG ===
png_path = Path(__file__).parent / "Logo 02-8.png"

# === Función para convertir imagen a base64 ===
def image_to_base64(image_path):
    img = Image.open(image_path)
    buffered = BytesIO()
    img.save(buffered, format="PNG")
    return base64.b64encode(buffered.getvalue()).decode()

# === Mostrar título centrado ===
st.markdown(
    "<h1 style='text-align:center; color:#003636;'>Generador de Propuestas MyMA</h1>",
    unsafe_allow_html=True
)

# === Mostrar imagen al 80% centrada ===
if png_path.exists():
    img_base64 = image_to_base64(png_path)
    st.markdown(
        f"""
        <div style="display: flex; justify-content: center; margin-top: 20px;">
            <img src="data:image/png;base64,{img_base64}" style="width:40%; max-width:800px;" />
        </div>
        """,
        unsafe_allow_html=True
    )
else:
    st.error("❌ No se encontró el archivo 'Logo 02.png'.")

# === Pie de página con firma ===
st.markdown(
    "<br><hr style='border:1px solid #DDD;'>"
    "<div style='text-align:center;'>Desarrollado por MyMA Lab 🤖</div>",
    unsafe_allow_html=True
)
