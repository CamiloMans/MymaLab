#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Script de prueba para verificar todas las importaciones"""

print("Probando importaciones...")

try:
    import streamlit as st
    print("✓ streamlit")
except Exception as e:
    print(f"✗ streamlit: {e}")

try:
    import pandas as pd
    print("✓ pandas")
except Exception as e:
    print(f"✗ pandas: {e}")

try:
    from docx import Document
    print("✓ python-docx")
except Exception as e:
    print(f"✗ python-docx: {e}")

try:
    from PIL import Image
    print("✓ Pillow")
except Exception as e:
    print(f"✗ Pillow: {e}")

try:
    import matplotlib.pyplot as plt
    print("✓ matplotlib")
except Exception as e:
    print(f"✗ matplotlib: {e}")

try:
    import plotly.express as px
    print("✓ plotly")
except Exception as e:
    print(f"✗ plotly: {e}")

try:
    from openpyxl import load_workbook
    print("✓ openpyxl")
except Exception as e:
    print(f"✗ openpyxl: {e}")

print("\nProbando acceso a archivos...")

import os
from pathlib import Path

archivos_requeridos = [
    "input/IDComunas.csv",
    "00inicio/MyMA lab.png",
    "00inicio/Logo 02-8.png",
    "input/PPT_Tipo_Aire.docx",
    "input/PPT_Tipo_Aire.xlsx"
]

for archivo in archivos_requeridos:
    if os.path.exists(archivo):
        print(f"✓ {archivo}")
    else:
        print(f"✗ {archivo} - NO ENCONTRADO")

print("\nProbando lectura de CSV...")
try:
    import pandas as pd
    df = pd.read_csv("input/IDComunas.csv", encoding='ISO-8859-1', sep=';')
    print(f"✓ CSV leído correctamente. Filas: {len(df)}")
except Exception as e:
    print(f"✗ Error leyendo CSV: {e}")

print("\n¡Prueba completada!")

