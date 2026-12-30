import streamlit as st
import xml.etree.ElementTree as ET
import pandas as pd
import io
from collections import OrderedDict
import re
import numpy as np
import openpyxl
from openpyxl.styles import PatternFill, Font
from scipy import stats
import plotly.graph_objects as go
 
# 🎨 ESTILO GLOBAL
st.markdown("""
<style>

/* =========================================================
   CONFIGURACIÓN GENERAL
========================================================= */

.stApp {
    background-color: #f5f6f8;
    color: #1f2937;
}

.main {
    background-color: #f5f6f8;
}

body {
    background-color: #f5f6f8;
    color: #1f2937;
    font-family: 'Poppins', sans-serif;
}

.block-container {
    max-width: 1500px;
    padding-top: 2rem;
    padding-bottom: 3rem;
}


/* =========================================================
   ENCABEZADOS
========================================================= */

h1, h2, h3, h4 {
    color: #1f2937 !important;
    font-weight: 700 !important;
}


/* =========================================================
   ENCABEZADO PRINCIPAL
========================================================= */

.app-header {
    background: linear-gradient(
        135deg,
        #ffffff,
        #eef0f3
    );

    border: 1px solid #d9dde3;
    border-left: 5px solid #f2b705;

    border-radius: 14px;

    padding: 22px 28px;
    margin-bottom: 28px;

    box-shadow:
        0 4px 15px rgba(0,0,0,0.08);
}

.app-title {
    font-size: 30px;
    font-weight: 700;
    color: #1f2937;
}

.app-subtitle {
    font-size: 15px;
    color: #6b7280;
    margin-top: 7px;
}


/* =========================================================
   TÍTULOS DE SECCIÓN
========================================================= */

.section-title {
    text-align: center;

    font-size: 18px;
    font-weight: 700;

    color: #374151;

    margin-top: 25px;
    margin-bottom: 18px;
}


/* =========================================================
   FILE UPLOADER
========================================================= */

div[data-testid="stFileUploader"] {
    background-color: #ffffff !important;

    border: 2px dashed #cfd4da !important;

    border-radius: 14px !important;

    padding: 18px !important;

    transition: all 0.25s ease;

    box-shadow:
        0 2px 8px rgba(0,0,0,0.04);
}

div[data-testid="stFileUploader"]:hover {

    border-color: #f2b705 !important;

    background-color: #fffdf5 !important;

    box-shadow:
        0 4px 15px rgba(242,183,5,0.12);
}

div[data-testid="stFileUploader"] label {

    color: #374151 !important;

    font-weight: 600 !important;
}


/* =========================================================
   MÉTRICAS
========================================================= */

div[data-testid="stMetric"] {

    background-color: #ffffff !important;

    border: 1px solid #dfe3e8 !important;

    border-radius: 12px !important;

    padding: 14px !important;

    box-shadow:
        0 3px 12px rgba(0,0,0,0.06);

    transition: all 0.2s ease;
}

div[data-testid="stMetric"]:hover {

    border-color: #f2b705 !important;

    box-shadow:
        0 5px 18px rgba(242,183,5,0.12);

    transform: translateY(-1px);
}

div[data-testid="stMetricLabel"] {

    font-size: 14px !important;

    color: #6b7280 !important;

    font-weight: 500 !important;
}

div[data-testid="stMetricValue"] {

    font-size: 28px !important;

    color: #111827 !important;

    font-weight: 700 !important;
}


/* =========================================================
   TABLAS - CORRELACIÓN
========================================================= */

/* Contenedor de la tabla */
div[data-testid="stDataFrame"] {
    background-color: #ffffff !important;
    border: 1px solid #dfe3e8 !important;
    border-radius: 12px !important;
    overflow: hidden !important;
}

/* Toda la tabla */
div[data-testid="stDataFrame"] div {
    color: #1f2937 !important;
}

/* Encabezados */
div[data-testid="stDataFrame"] th {
    background-color: #e9ecef !important;
    color: #1f2937 !important;
    font-weight: 700 !important;
}

/* Celdas */
div[data-testid="stDataFrame"] td {
    background-color: #ffffff !important;
    color: #1f2937 !important;
}

/* Texto dentro de las celdas */
div[data-testid="stDataFrame"] span {
    color: #1f2937 !important;
}

/* Texto generado por Glide Data Grid */
div[data-testid="stDataFrame"] [role="gridcell"] {
    color: #1f2937 !important;
}

/* Encabezados del grid */
div[data-testid="stDataFrame"] [role="columnheader"] {
    color: #1f2937 !important;
    background-color: #e9ecef !important;
}

/* Hover */
div[data-testid="stDataFrame"] [role="gridcell"]:hover {
    background-color: #f3f4f6 !important;
}

/* Si usas st.table en alguna parte */
.dataframe {
    background-color: #ffffff !important;
    color: #1f2937 !important;
}

.dataframe th {
    background-color: #e9ecef !important;
    color: #1f2937 !important;
}

.dataframe td {
    background-color: #ffffff !important;
    color: #1f2937 !important;
}


/* =========================================================
   SELECTBOX
========================================================= */

div[data-baseweb="select"] > div {

    background-color: #ffffff !important;

    border: 1px solid #cfd4da !important;

    border-radius: 10px !important;

    color: #1f2937 !important;
}

div[data-baseweb="select"] > div:hover {

    border-color: #f2b705 !important;
}


/* =========================================================
   INPUTS
========================================================= */

input,
textarea {

    background-color: #ffffff !important;

    color: #1f2937 !important;

    border: 1px solid #cfd4da !important;

    border-radius: 8px !important;
}

input:focus,
textarea:focus {

    border-color: #f2b705 !important;

    box-shadow:
        0 0 0 1px #f2b705 !important;
}


/* =========================================================
   BOTONES
========================================================= */

.stButton > button {

    background-color: #f2b705 !important;

    color: #1f2937 !important;

    border: none !important;

    border-radius: 10px !important;

    padding: 10px 24px !important;

    font-weight: 700 !important;

    transition: all 0.2s ease;
}

.stButton > button:hover {

    background-color: #e0a900 !important;

    color: #111827 !important;

    transform: translateY(-1px);

    box-shadow:
        0 5px 15px rgba(242,183,5,0.20);
}


/* =========================================================
   BOTÓN DESCARGA
========================================================= */

div.stDownloadButton > button {

    background-color: #f2b705 !important;

    color: #1f2937 !important;

    font-weight: 700 !important;

    border-radius: 10px !important;

    border: none !important;

    padding: 10px 25px !important;

    transition: all 0.2s ease;
}

div.stDownloadButton > button:hover {

    background-color: #e0a900 !important;

    box-shadow:
        0 5px 15px rgba(242,183,5,0.20);
}


/* =========================================================
   EXPANDER
========================================================= */

div[data-testid="stExpander"] {

    background-color: #ffffff !important;

    border: 1px solid #dfe3e8 !important;

    border-radius: 12px !important;

    box-shadow:
        0 3px 10px rgba(0,0,0,0.05);
}


/* =========================================================
   GRAFICA
========================================================= */

div[data-testid="stPlotlyChart"] {

    background-color: #ffffff !important;

    border: 1px solid #dfe3e8 !important;

    border-radius: 14px !important;

    padding: 8px !important;

    box-shadow:
        0 4px 15px rgba(0,0,0,0.07);
}


/* =========================================================
   ALERTAS / MENSAJES
========================================================= */

div[data-testid="stAlert"] {

    border-radius: 10px !important;

    border: 1px solid #dfe3e8 !important;
}


/* =========================================================
   SEPARADORES
========================================================= */

hr {

    border: none;

    border-top: 1px solid #d9dde3;

    margin: 28px 0;
}


/* =========================================================
   SCROLLBAR
========================================================= */

::-webkit-scrollbar {

    width: 8px;
}

::-webkit-scrollbar-track {

    background: #eef0f3;
}

::-webkit-scrollbar-thumb {

    background: #c5cbd3;

    border-radius: 10px;
}

::-webkit-scrollbar-thumb:hover {

    background: #f2b705;
}


/* =========================================================
   TEXTO GENERAL DE STREAMLIT
========================================================= */

.stMarkdown,
.stText,
label {

    color: #374151 !important;
}


/* =========================================================
   RADIO / CHECKBOX
========================================================= */

div[data-testid="stCheckbox"] label,
div[data-testid="stRadio"] label {

    color: #374151 !important;
}


/* =========================================================
   FILE NAME / ARCHIVOS CARGADOS
========================================================= */

div[data-testid="stFileUploaderFile"] {

    background-color: #f8f9fa !important;

    border: 1px solid #dfe3e8 !important;

    border-radius: 8px !important;
}

</style>
""", unsafe_allow_html=True)


# 📄 ENCABEZADO PRINCIPAL
st.markdown("""
<div class="app-header">
<div class="app-title">📄 Comparativo PU T2</div>
<div class="app-subtitle">Comparación de mediciones PERCEPTRON vs CMM</div>
</div>
""", unsafe_allow_html=True)
#st.title("📄 Comparativo PU T2")
def procesar_perceptron_txt(archivo):
    contenido = archivo.read().decode("latin-1").splitlines()
    encabezados, mediciones = [], []
    encabezado_encontrado = False
    for linea in contenido:
        partes = linea.strip().split("\t")
        if "JSN" in partes and "PSN" in partes:
            encabezados = partes
            encabezado_encontrado = True
            continue
        # Solo leer mediciones después del encabezado real.
        if not encabezado_encontrado:
            continue
        if (
            partes
            and len(partes) >= 2
            and partes[0].strip().upper()
            not in ["NOMINAL", "USL", "LSL", "UTL", "LTL", "URL", "LRL"]
        ):
            mediciones.append(partes)
    if not encabezados or not mediciones:
        return None, []
    filas_med = []
    for med in mediciones:
        fila = OrderedDict({
            "JSN": med[0],
            "PSN": med[1] if len(med) > 1 else "",
            "Fecha": med[2] if len(med) > 2 else "",
            "Hora": med[3] if len(med) > 3 else ""
        })
        for i, col in enumerate(encabezados[4:], start=4):
            fila[col] = med[i] if i < len(med) else ""
        filas_med.append(fila)
    eje_cols = encabezados[4:]
    return pd.DataFrame(filas_med), eje_cols

def procesar_cmm_txt(archivo):

    contenido = archivo.read().decode("latin-1").splitlines()

    # =========================
    # OBTENER JSN
    # =========================
    jsn = ""

    for linea in contenido:
        m = re.search(
            r"TRACEFIELD\s+JSN\s*=\s*(\S+)",
            linea,
            re.IGNORECASE
        )

        if m:
            jsn = m.group(1).strip()
            break

    # =========================
    # VARIABLES
    # =========================
    mediciones = OrderedDict()
    dim_actual = None
    leyendo_axis = False

    # =========================
    # RECORRER ARCHIVO
    # =========================
    for linea in contenido:

        linea_limpia = linea.strip()

        # -------------------------
        # DETECTAR DIM
        # -------------------------
        m_dim = re.match(
            r"^\*?\s*DIM\s+(.+?)\s*$",
            linea_limpia,
            re.IGNORECASE
        )

        if m_dim:

            # Nuevo DIM
            dim_actual = m_dim.group(1).strip()

            dim_actual = (
                dim_actual
                .replace("&#x20;", " ")
                .replace("&amp;", "&")
                .strip()
            )

            # MUY IMPORTANTE:
            # al entrar a un nuevo DIM,
            # todavía no estamos leyendo valores
            leyendo_axis = False

            continue

        # -------------------------
        # DETECTAR ENCABEZADO AX
        # -------------------------
        if re.match(
            r"^\*?\s*AX\s+",
            linea_limpia,
            re.IGNORECASE
        ):

            if (
                "MEAS" in linea_limpia.upper()
                and "DEV" in linea_limpia.upper()
            ):
                leyendo_axis = True

            continue

        # ==================================================
        # AQUÍ VA EL BLOQUE QUE ME PREGUNTASTE
        # ==================================================
        if leyendo_axis and dim_actual is not None:

            m_axis = re.match(
                r"^([XYZM])\s+(.+)$",
                linea_limpia,
                re.IGNORECASE
            )

            if m_axis:

                eje = m_axis.group(1).upper()

                valores = m_axis.group(2).split()

                if len(valores) >= 5:

                    try:
                        dev = float(valores[4])

                    except ValueError:
                        continue

                    nombre_cmm = f"{dim_actual}[{eje}]"

                    mediciones[nombre_cmm] = dev

                continue

        # -------------------------
        # TERMINAR BLOQUE AX
        # -------------------------
        if (
            linea_limpia.upper().startswith("POINTDATA")
            or linea_limpia.upper().startswith("*POINTDATA")
            or linea_limpia.upper().startswith("TRACEFIELD")
            or linea_limpia.upper().startswith("*TRACEFIELD")
        ):
            leyendo_axis = False

    # =========================
    # VALIDAR JSN
    # =========================
    if not jsn:
        return None, []

    if not mediciones:
        return None, []

    # =========================
    # CREAR FILA
    # =========================
    fila = OrderedDict({
        "JSN": jsn,
        "PSN": jsn,
        "Fecha": "",
        "Hora": ""
    })

    fila.update(mediciones)

    return (
        pd.DataFrame([fila]),
        list(mediciones.keys())
    )

def procesar_archivo(archivo, tipo):
    if tipo == "perceptron":
        return procesar_perceptron_txt(archivo)
    return procesar_cmm_txt(archivo)
# --- MAPEO DE EJES ---
FORCED_MAP = {
############ FRONTAL ##################
    "1100R[X]" : "1100R[X]",
    "1100R[Y]" : "1100R[Y]",
    "1100R[Z]" : "1100R[Z]",
    "1100L[X]" : "1100L[X]",
    "1100L[Y]" : "1100L[Y]",
    "1100L[Z]" : "1100L[Z]",
    "3000L PQC-15[X]": "3000L[X]",
    "3000L PQC-15[Y]": "3000L[Y]",
    "3000L PQC-15[Z]": "3000L[Z]",
    "3000R PQC-24[X]": "3000R[X]",
    "3000R PQC-24[Y]": "3000R[Y]",
    "3000R PQC-24[Z]": "3000R[Z]",
    "3003L PQC-15[X]": "3003L[X]",
    "3003L PQC-15[Y]": "3003L[Y]",
    "3003L PQC-15[Z]": "3003L[Z]",
    "3003R PQC-24[X]": "3003R[X]",
    "3003R PQC-24[Y]": "3003R[Y]",
    "3003R PQC-24[Z]": "3003R[Z]",
    "3004L PQC-18[X]": "3004L[X]",
    "3004L PQC-18[Y]": "3004L[Y]",
    "3004L PQC-18[Z]": "3004L[Z]",
    "3004R PQC-18[X]": "3004R[X]",
    "3004R PQC-18[Y]": "3004R[Y]",
    "3004R PQC-18[Z]": "3004R[Z]",
    "3005L PQC-18[X]": "3005L[X]",
    "3005L PQC-18[Y]": "3005L[Y]",
    "3005L PQC-18[Z]": "3005L[Z]",
    "3005R PQC-18[X]": "3005R[X]",
    "3005R PQC-18[Y]": "3005R[Y]",
    "3005R PQC-18[Z]": "3005R[Z]",
    "3006L PQC-18[X]": "3006L[X]",
    "3006L PQC-18[Y]": "3006L[Y]",
    "3006L PQC-18[Z]": "3006L[Z]",
    "3006R PQC-18[X]": "3006R[X]",
    "3006R PQC-18[Y]": "3006R[Y]",
    "3006R PQC-18[Z]": "3006R[Z]",
    "3007L PQC-18[X]": "3007L[X]",
    "3007L PQC-18[Y]": "3007L[Y]",
    "3007L PQC-18[Z]": "3007L[Z]",
    "3007R PQC-18[X]": "3007R[X]",
    "3007R PQC-18[Y]": "3007R[Y]",
    "3007R PQC-18[Z]": "3007R[Z]",
    "3083L[X]": "3083L[X]",
    "3083L[Y]": "3083L[Y]",
    "3083L[Z]": "3083L[Z]",
    "3083R PQC-43[X]": "3083R[X]",
    "3083R PQC-43[Y]": "3083R[Y]",
    "3083R PQC-43[Z]": "3083R[Z]",
    "3083AL[X]": "3083AL[X]",
    "3083AL[Y]": "3083AL[Y]",
    "3083AL[Z]": "3083AL[Z]",
    "3024R[X]" : "3024R[X]",
    "3024R[Y]" : "3024R[Y]",
    "3024R[Z] ": "3024R[Z]",
    "3024L[X]" : "3024L[X]",
    "3024L[Y]" : "3024L[Y]",
    "3024L[Z]" : "3024L[Z]",
    "3088L PQC-36[X]": "3088L_P34[X]",
    "3088L PQC-36[Y]":	"3088L_P34[Y]",
    "3088L PQC-36[Z]":	"3088L_P34[Z]",
    "3088R PQC-36[X]": "3088R_P34[X]",
    "3088R PQC-36[Y]": "3088R_P34[Y]",
    "3088R PQC-36[Z]": "3088R_P34[Z]",
    "3123R PQC-48[X]": "3123R[X]",
    "3123R PQC-48[Y]": "3123R[Y]",
    "3123R PQC-48[Z]": "3123R[Z]",
    "3123L PQC-48[X]": "3123L[X]",
    "3123L PQC-48[Y]": "3123L[Y]",
    "3123L PQC-48[Z]": "3123L[Z]",

    "3090L-L[X]": "3090L_P34[X]",
    "3090L-L[Y]": "3090L_P34[Y]",
    "3090L-L[Z]": "3090L_P34[Z]",

    "3090R-L[X]": "3090R_P34[X]",
    "3090R-L[Y]": "3090R_P34[Y]",
    "3090R-L[Z]": "3090R_P34[Z]",

    "3091R [X]": "3091R[X]",
    "3091R [Y]": "3091R[Y]",
    "3091R [Z]": "3091R[Z]",
    "3091R-PQC-63[X]": "3091R[X]",
    "3091R-PQC-63[Y]": "3091R[Y]",
    "3091R-PQC-63[Z]": "3091R[Z]", 
    "3091LH[X]": "3091L[X]",
    "3091LH[Y]": "3091L[Y]",
    "3091LH[Z]": "3091L[Z]",
    "3092L[X]": "3092L[X]",
    "3092L[Y]": "3092L[Y]",
    "3092L[Z]": "3092L[Z]",
    "3092R PQC-65[X]": "3092R[X]",
    "3092R PQC-65[Y]": "3092R[Y]",
    "3092R PQC-65[Z]": "3092R[Z]",

    "3093LH[X]": "3093L[X]",
    "3093LH[Y]": "3093L[Y]",
    "3093LH[Z]": "3093L[Z]",
    "3093R[X]": "3093R[X]",
    "3093R[Y]": "3093R[Y]",
    "3093R[Z]": "3093R[Z]",

    "7233R[X]": "7233RH_B[X]",
    "7233R[Y]": "7233RH_B[Y]",
    "7233R[Z]": "7233RH_B[Z]",
    "7233L[X]": "7233LH_A[X]",
    "7233L[Y]": "7233LH_A[Y]",
    "7233L[Z]": "7233LH_A[Z]",
    "PT-7028R[X]": "7028R[X]",
    "PT-7028R[Y]": "7028R[Y]",
    "PT-7028R[Z] ": "7028R[Z]",
    "PT-7028L[X]": "7028L[X]",
    "PT-7028L[Y]": "7028L[Y]",
    "PT-7028L[Z]": "7028L[Z]",
    "PT-7026R[X]": "7026R[X]",
    "PT-7026R[Y]": "7026R[Y]",
    "PT-7026R[Z] ": "7026R[Z]",
    "PT-7026L[X]": "7026L[X]",
    "PT-7026L[Y]": "7026L[Y]",
    "PT-7026L[Z]": "7026L[Z]",
    ############# REAR ###################
    "1101L[X]": "1101L[X]",
    "1101L[Y]": "1101L[Y]",
    "1101L[Z]": "1101L[Z]",
    "1101R[X]": "1101R[X]",
    "1101R[Y]": "1101R[Y]",
    "1101R[Z]": "1101R[Z]",
    "7016R[X]": "7016R[X]",
    "7016R[Y]": "7016R[Y]",
    "7016R[Z]": "7016R[Z]",
    "7016L[X]": "7016L[X]",
    "7016L[Y]": "7016L[Y]",
    "7016L[Z]": "7016L[Z]",
    "7017L[X]": "7017L[X]",
    "7017L[Y]": "7017L[Y]",
    "7017L[Z]": "7017L[Z]",
    "7017R[X]": "7017R[X]",
    "7017R[Y]": "7017R[Y]",
    "7017R[Z]": "7017R[Z]",
    "7018L[X]": "7018L[X]",
    "7018L[Y]": "7018L[Y]",
    "7018L[Z]": "7018L[Z]",
    "7018R[X]": "7018R[X]",
    "7018R[Y]": "7018R[Y]",
    "7018R[Z]": "7018R[Z]",
    "7020L[X]": "7020L[X]",
    "7020L[Y]": "7020L[Y]",
    "7020L[Z]": "7020L[Z]",
    "7020L[X]": "7020L_T2[X]",
    "7020L[Y]": "7020L_T2[Y]",
    "7020L[Z]": "7020L_T2[Z]",
    "7020R[X]": "7020R_T2[X]",
    "7020R[Y]": "7020R_T2[Y]",
    "7020R[Z]": "7020R_T2[Z]",
    "7020R[X]": "7020R[X]",
    "7020R[Y]": "7020R[Y]",
    "7020R[Z]": "7020R[Z]",
    "7022L[X]": "7022L[X]",
    "7022L[Y]": "7022L[Y]",
    "7022L[Z]": "7022L[Z]",
    "7022R[X]": "7022R[X]",
    "7022R[Y]": "7022R[Y]",
    "7022R[Z]": "7022R[Z]",
    "7065L_NUT[X]": "7065L_NUT1[X]",
    "7065L_NUT[Y]": "7065L_NUT1[Y]",
    "7065L_NUT[Z]": "7065L_NUT1[Z]",
    "7065R_NUT[X]": "7065R_NUT1[X]",
    "7065R_NUT[Y]": "7065R_NUT1[Y]",
    "7065R_NUT[Z]": "7065R_NUT1[Z]",
    "7097AL[X]": "7097L[X]",
    "7097AL[Y]": "7097L[Y]",
    "7097AL[Z]": "7097L[Z]",
    "7097AR[X]": "7097R[X]",
    "7097AR[Y]": "7097R[Y]",
    "7097AR[Z]": "7097R[Z]",
    "7116L[X]": "7116L[X]",
    "7116L[Y]": "7116L[Y]",
    "7116L[Z]": "7116L[Z]",
    "7120L[X]": "7120L[X]",
    "7120L[Y]": "7120L[Y]",
    "7120L[Z]": "7120L[Z]",
    "7230L[X]": "7230L[X]",
    "7230L[Y]": "7230L[Y]",
    "7230L[Z]": "7230L[Z]",
    ############ REAR FLEX ################
    "1101L[X]": "1101L_PU[X]",
    "1101L[Y]": "1101L_PU[Y]",
    "1101L[Z]": "1101L_PU[Z]",
    
    "1101R[X]": "1101R_PU[X]",
    "1101R[Y]": "1101R_PU[Y]",
    "1101R[Z]": "1101R_PU[Z]",

    "1101L[X]": "1101L_PU[X]",
    "1101L[Y]": "1101L_PU[Y]",
    "1101L[Z]": "1101L_PU[Z]",
    "1101R[X]": "1101R_PU[X]",
    "1101R[Y]": "1101R_PU[Y]",
    "1101R[Z]": "1101R_PU[Z]",
    "7016R[X]": "7016R_PU[X]",
    "7016R[Y]": "7016R_PU[Y]",
    "7016R[Z]": "7016R_PU[Z]",
    "7016L[X]": "7016L_PU[X]",
    "7016L[Y]": "7016L_PU[Y]",
    "7016L[Z]": "7016L_PU[Z]",
    "7017L[X]": "7017L_PU[X]",
    "7017L[Y]": "7017L_PU[Y]",
    "7017L[Z]": "7017L_PU[Z]",
    "7017R[X]": "7017R_PU[X]",
    "7017R[Y]": "7017R_PU[Y]",
    "7017R[Z]": "7017R_PU[Z]",
    "7018L[X]": "7018L_PU[X]",
    "7018L[Y]": "7018L_PU[Y]",
    "7018L[Z]": "7018L_PU[Z]",
    "7018R[X]": "7018R_PU[X]",
    "7018R[Y]": "7018R_PU[Y]",
    "7018R[Z]": "7018R_PU[Z]",
    "7020L[X]": "7020L_PU[X]",
    "7020L[Y]": "7020L_PU[Y]",
    "7020L[Z]": "7020L_PU[Z]",
    "7020R[X]": "7020R_PU[X]",
    "7020R[Y]": "7020R_PU[Y]",
    "7020R[Z]": "7020R_PU[Z]",
    "7022L[X]": "7022L_PU[X]",
    "7022L[Y]": "7022L_PU[Y]",
    "7022L[Z]": "7022L_PU[Z]",
    "7022R[X]": "7022R_PU[X]",
    "7022R[Y]": "7022R_PU[Y]",
    "7022R[Z]": "7022R_PU[Z]",
    "7065_NUT[X]": "7065L_NUT1_PU[X]",
    "7065_NUT[Y]": "7065L_NUT1_PU[Y]",
    "7065_NUT[Z]": "7065L_NUT1_PU[Z]",
    "7065R_NUT[X]": "7065R_NUT1_PU[X]",
    "7065R_NUT[Y]": "7065R_NUT1_PU[Y]",
    "7065R_NUT[Z]": "7065R_NUT1_PU[Z]",
    ############ REAR PU ################
    "1101L[X]": "1101L[X]",
    "1101L[Y]": "1101L[Y]",
    "1101L[Z]": "1101L[Z]",
    
    "1101R[X]": "1101R[X]",
    "1101R[Y]": "1101R[Y]",
    "1101R[Z]": "1101R[Z]",

    "1101L[X]": "1101L[X]",
    "1101L[Y]": "1101L[Y]",
    "1101L[Z]": "1101L[Z]",
    "1101R[X]": "1101R[X]",
    "1101R[Y]": "1101R[Y]",
    "1101R[Z]": "1101R[Z]",

    "7016R[X]": "7016 RH[X]",
    "7016R[Y]": "7016 RH[Y]",
    "7016R[Z]": "7016 RH[Z]",
    "7016R[X]": "7016_RH[X]",
    "7016R[Y]": "7016_RH[Y]",
    "7016R[Z]": "7016_RH[Z]",

    "7016L[X]": "7016L[X]",
    "7016L[Y]": "7016L[Y]",
    "7016L[Z]": "7016L[Z]",
    "7017L[X]": "7017L[X]",
    "7017L[Y]": "7017L[Y]",
    "7017L[Z]": "7017L[Z]",
    "7017R[X]": "7017_RH[X]",
    "7017R[Y]": "7017_RH[Y]",
    "7017R[Z]": "7017_RH[Z]",
    "7018L[X]": "7018L[X]",
    "7018L[Y]": "7018L[Y]",
    "7018L[Z]": "7018L[Z]",
    "7018R[X]": "7018R[X]",
    "7018R[Y]": "7018R[Y]",
    "7018R[Z]": "7018R[Z]",
    "7020L[X]": "7020L_T2[X]",
    "7020L[Y]": "7020L_T2[Y]",
    "7020L[Z]": "7020L_T2[Z]",
    "7020R[X]": "7020R_T2[X]",
    "7020R[Y]": "7020R_T2[Y]",
    "7020R[Z]": "7020R_T2[Z]",
    "7022L[X]": "7022L[X]",
    "7022L[Y]": "7022L[Y]",
    "7022L[Z]": "7022L[Z]",
    "7022R[X]": "7022R[X]",
    "7022R[Y]": "7022R[Y]",
    "7022R[Z]": "7022R[Z]",
    "7065_NUT[X]": "7065L_NUT1[X]",
    "7065_NUT[Y]": "7065L_NUT1[Y]",
    "7065_NUT[Z]": "7065L_NUT1[Z]",
    "7065R_NUT[X]": "7065R_NUT1[X]",
    "7065R_NUT[Y]": "7065R_NUT1[Y]",
    "7065R_NUT[Z]": "7065R_NUT1[Z]",
    ############# FINAL ###################
    "1000L[Y]" : "1000L[Y]",
    "1000R[Y]" : "1000R[Y]",
    "1101L[X]" : "1101L_543[X]",
    "1101L[Y]" : "1101L_543[Y]",
    "1101L[Z]" : "1101L_543[Z]",
    "1101R[X]" : "1101R_543[X]",
    "1101R[Y]" : "1101R_543[Y]",
    "1101R[Z]" : "1101R_543[Z]",
    "3000L PQC-15[X]": "3000L[X]",
    "3000L PQC-15[Y]": "3000L[Y]",
    "3000L PQC-15[Z]": "3000L[Z]",
    "3000R PQC-24[X]": "3000R[X]",
    "3000R PQC-24[Y]": "3000R[Y]",
    "3000R PQC-24[Z]": "3000R[Z]",
    "3003L PQC-15[X]": "3003L[X]",
    "3003L PQC-15[Y]": "3003L[Y]",
    "3003L PQC-15[Z]": "3003L[Z]",
    "3003R PQC-24[X]": "3003R[X]",
    "3003R PQC-24[Y]": "3003R[Y]",
    "3003R PQC-24[Z]": "3003R[Z]",
    "3004L PQC-18[X]": "3004L[X]",
    "3004L PQC-18[Y]": "3004L[Y]",
    "3004L PQC-18[Z]": "3004L[Z]",
    "3004R PQC-18[X]": "3004R[X]",
    "3004R PQC-18[Y]": "3004R[Y]",
    "3004R PQC-18[Z]": "3004R[Z]",
    "3005L PQC-18[X]": "3005L[X]",
    "3005L PQC-18[Y]": "3005L[Y]",
    "3005L PQC-18[Z]": "3005L[Z]",
    "3005R PQC-18[X]": "3005R[X]",
    "3005R PQC-18[Y]": "3005R[Y]",
    "3005R PQC-18[Z]": "3005R[Z]",
    "3006L PQC-18[X]": "3006L[X]",
    "3006L PQC-18[Y]": "3006L[Y]",
    "3006L PQC-18[Z]": "3006L[Z]",
    "3006R PQC-18[X]": "3006R[X]",
    "3006R PQC-18[Y]": "3006R[Y]",
    "3006R PQC-18[Z]": "3006R[Z]",
    "3007L PQC-18[X]": "3007L[X]",
    "3007L PQC-18[Y]": "3007L[Y]",
    "3007L PQC-18[Z]": "3007L[Z]",
    "3007R PQC-18[X]": "3007R[X]",
    "3007R PQC-18[Y]": "3007R[Y]",
    "3007R PQC-18[Z]": "3007R[Z]",
    "3084AL PQC 41[X]": "3084AL[X]",
    "3084AL PQC 41[Y]": "3084AL[Y]",
    "3084AL PQC 41[Z]": "3084AL[Z]",
    "3084BL PQC-41[X]": "3084BL[X]",
    "3084BL PQC-41[Y]": "3084BL[Y]",
    "3084BL PQC-41[Z]": "3084BL[Z]",
    # 3124L
    "3124L PQC-9[X]": "3124L_P12[X]",
    "3124L PQC-9[Y]": "3124L_P12[Y]",
    "3124L PQC-9[Z]": "3124L_P12[Z]",

    # 3124R
    "3124R PQC-9[X]": "3124R_P9[X]",
    "3124R PQC-9[Y]": "3124R_P9[Y]",
    "3124R PQC-9[Z]": "3124R_P9[Z]",

    # 3125L
    "3125L PQC-9[X]": "3125L_P12[X]",
    "3125L PQC-9[Y]": "3125L_P12[Y]",
    "3125L PQC-9[Z]": "3125L_P12[Z]",

    # 3125R
    "3125R PQC-9[X]": "3125R_P9[X]",
    "3125R PQC-9[Y]": "3125R_P9[Y]",
    "3125R PQC-9[Z]": "3125R_P9[Z]",

    # 3126L
    "3126L PQC-9[X]": "3126L_P12[X]",
    "3126L PQC-9[Y]": "3126L_P12[Y]",
    "3126L PQC-9[Z]": "3126L_P12[Z]",

    # 3126R
    "3126R PQC-9[X]": "3126R_P9[X]",
    "3126R PQC-9[Y]": "3126R_P9[Y]",
    "3126R PQC-9[Z]": "3126R_P9[Z]",      
    ##############################################
    "5001L[X]": "5001L[X]",
    "5001L[Y]": "5001L[Y]",
    "5001L[Z]": "5001L[Z]",
    "5001R[X]": "5001R[X]",
    "5001R[Y]": "5001R[Y]",
    "5001R[Z]": "5001R[Z]",
    "7002L PQC-3[X]": "7002L_P1_3[X]",
    "7002L PQC-3[Y]": "7002L_P1_3[Y]",
    "7002L PQC-3[Z]": "7002L_P1_3[Z]",
    "7002R PQC-3[X]": "7002R_P1_3[X]",
    "7002R PQC-3[Y]": "7002R_P1_3[Y]",
    "7002R PQC-3[Z]": "7002R_P1_3[Z]",
    "7005L PQC-3[X]": "7005L_P1_3[X]",
    "7005L PQC-3[Y]": "7005L_P1_3[Y]",
    "7005L PQC-3[Z]": "7005L_P1_3[Z]",
    "7005R PQC-3[X]": "7005R_P1_3[X]",
    "7005R PQC-3[Y]": "7005R_P1_3[Y]",
    "7005R PQC-3[Z]": "7005R_P1_3[Z]",
    "7006L PQC-3[X]": "7006L_P1_3[X]",
    "7006L PQC-3[Y]": "7006L_P1_3[Y]",
    "7006L PQC-3[Z]": "7006L_P1_3[Z]",
    "7006R PQC-3[X]": "7006R_P1_3[X]",
    "7006R PQC-3[Y]": "7006R_P1_3[Y]",
    "7006R PQC-3[Z]": "7006R_P1_3[Z]",
    "7007L PQC-3[X]": "7007L_743_543_P1_3[X]",
    "7007L PQC-3[Y]": "7007L_743_543_P1_3[Y]",
    "7007L PQC-3[Z]": "7007L_743_543_P1_3[Z]",
    "7007R PQC-3[X]": "7007R_743_543_P1_3[X]",
    "7007R PQC-3[Y]": "7007R_743_543_P1_3[Y]",
    "7007R PQC-3[Z]": "7007R_743_543_P1_3[Z]",
    "7012L PQC-3[X]": "7012L[X]",
    "7012L PQC-3[Y]": "7012L[Y]",
    "7012L PQC-3[Z]": "7012L[Z]",
    "7013L PQC-3[X]": "7013L[X]",
    "7013L PQC-3[Y]": "7013L[Y]",
    "7013L PQC-3[Z]": "7013L[Z]",
    "7022L[X]": "7022L_543[X]",
    "7022L[Y]": "7022L_543[Y]",
    "7022L[Z]": "7022L_543[Z]",
    "7022R[X]": "7022R_543[X]",
    "7022R[Y]": "7022R_543[Y]",
    "7022R[Z]": "7022R_543[Z]",
    "7026L[X]": "7026L[X]",
    "7026L[Y]": "7026L[Y]",
    "7026L[Z]": "7026L[Z]",
    "7026R[X]": "7026R[X]",
    "7026R[Y]": "7026R[Y]",
    "7026R[Z]": "7026R[Z]",
    "7027L[X]": "7027L[X]",
    "7027L[Y]": "7027L[Y]",
    "7027L[Z]": "7027L[Z]",
    "7027R[X]": "7027R[X]",
    "7027R[Y]": "7027R[Y]",
    "7027R[Z]": "7027R[Z]",
    "7028L[X]": "7028L[X]",
    "7028L[Y]": "7028L[Y]",
    "7028L[Z]": "7028L[Z]",
    "7028R[X]": "7028R[X]",
    "7028R[Y]": "7028R[Y]",
    "7028R[Z]": "7028R[Z]",
    "7029L[X]": "7029L[X]",
    "7029L[Y]": "7029L[Y]",
    "7029L[Z]": "7029L[Z]",
    "7029R[X]": "7029R[X]",
    "7029R[Y]": "7029R[Y]",
    "7029R[Z]": "7029R[Z]",
    "7035L[X]": "7035L[X]",
    "7035L[Y]": "7035L[Y]",
    "7035L[Z]": "7035L[Z]",
    "7200L PQC-3[X]": "7200L[X]",
    "7200L PQC-3[Y]": "7200L[Y]",
    "7200L PQC-3[Z]": "7200L[Z]",
    "7200R PQC-3[X]": "7200R[X]",
    "7200R PQC-3[Y]": "7200R[Y]",
    "7200R PQC-3[Z]": "7200R[Z]",
    "7201L PQC-3[X]": "7201L[X]",
    "7201L PQC-3[Y]": "7201L[Y]",
    "7201L PQC-3[Z]": "7201L[Z]",
    "7201R PQC-3[X]": "7201R[X]",
    "7201R PQC-3[Y]": "7201R[Y]",
    "7201R PQC-3[Z]": "7201R[Z]",
    "7202L PQC-3[X]": "7202L[X]",
    "7202L PQC-3[Y]": "7202L[Y]",
    "7202L PQC-3[Z]": "7202L[Z]",
    "7202R PQC-3[X]": "7202R[X]",
    "7202R PQC-3[Y]": "7202R[Y]",
    "7202R PQC-3[Z]": "7202R[Z]",
    "7203L PQC-3[X]": "7203L[X]",
    "7203L PQC-3[Y]": "7203L[Y]",
    "7203L PQC-3[Z]": "7203L[Z]",
    "7203R PQC-3[X]": "7203R[X]",
    "7203R PQC-3[Y]": "7203R[Y]",
    "7203R PQC-3[Z]": "7203R[Z]",
    "7204L PQC-3[X]": "7204L[X]",
    "7204L PQC-3[Y]": "7204L[Y]",
    "7204L PQC-3[Z]": "7204L[Z]",
    "7204R PQC-3[X]": "7204R[X]",
    "7204R PQC-3[Y]": "7204R[Y]",
    "7204R PQC-3[Z]": "7204R[Z]",
    "7205L PQC-3[X]": "7205L[X]",
    "7205L PQC-3[Y]": "7205L[Y]",
    "7205L PQC-3[Z]": "7205L[Z]",
    "7205R PQC-3[X]": "7205R[X]",
    "7205R PQC-3[Y]": "7205R[Y]",
    "7205R PQC-3[Z]": "7205R[Z]",
    "7206L PQC-3[X]": "7206L_743_543[X]",
    "7206L PQC-3[Y]": "7206L_743_543[Y]",
    "7206L PQC-3[Z]": "7206L_743_543[Z]",
    "7206R PQC-3[X]": "7206R_743_543[X]",
    "7206R PQC-3[Y]": "7206R_743_543[Y]",
    "7206R PQC-3[Z]": "7206R_743_543[Z]",
    "7207L PQC-3[X]": "7207L_743_543[X]",
    "7207L PQC-3[Y]": "7207L_743_543[Y]",
    "7207L PQC-3[Z]": "7207L_743_543[Z]",
    "7207R PQC-3[X]": "7207R_743_543[X]",
    "7207R PQC-3[Y]": "7207R_743_543[Y]",
    "7207R PQC-3[Z]": "7207R_743_543[Z]",
    "7208L PQC-3[X]": "7208L[X]",
    "7208L PQC-3[Y]": "7208L[Y]",
    "7208L PQC-3[Z]": "7208L[Z]",
    "7208R PQC-3[X]": "7208R[X]",
    "7208R PQC-3[Y]": "7208R[Y]",
    "7208R PQC-3[Z]": "7208R[Z]",
    "9906XLD[X]": "9906XLD[X]",
    "9906XLD[Y]": "9906XLD[Y]",
    "9906XLD[Z]": "9906XLD[Z]",
    "9906XRD PQC-3[X]": "9906XRD[X]",
    "9906XRD PQC-3[Y]": "9906XRD[Y]",
    "9906XRD PQC-3[Z]": "9906XRD[Z]",
    "9907XLD PQC-3[X]": "9907XLD[X]",
    "9907XLD PQC-3[Y]": "9907XLD[Y]",
    "9907XLD PQC-3[Z]": "9907XLD[Z]",
    "9907XRD PQC-3[X]": "9907XRD[X]",
    "9907XRD PQC-3[Y]": "9907XRD[Y]",
    "9907XRD PQC-3[Z]": "9907XRD[Z]",
    "9908XLD PQC-3[X]": "9908XLD[X]",
    "9908XLD PQC-3[Y]": "9908XLD[Y]",
    "9908XLD PQC-3[Z]": "9908XLD[Z]",
    "9908XRD PQC-3[X]": "9908XRD[X]",
    "9908XRD PQC-3[Y]": "9908XRD[Y]",
    "9908XRD PQC-3[Z]": "9908XRD[Z]",
    "9909XRD PQC-3[X]" : "9909XRD[X]",
    "9909XRD PQC-3[Y]" : "9909XRD[Y]",
    "9909XRD PQC-3[Z]" : "9909XRD[Z]",
    "9910XRD-[X]" : "9910XRD[X]",
    "9910XRD-[Y]" : "9910XRD[Y]",
    "9910XRD-[Z]" : "9910XRD[Z]",
 ##############################################
    "3084AL PQC 41[X]": "3084AL_Fe[X]",
    "3084AL PQC 41[Y]": "3084AL_Fe[Y]",
    "3084AL PQC 41[Z]": "3084AL_Fe[Z]",
    "3084BL PQC-41[X]": "3084BL_Fe[X]",
    "3084BL PQC-41[Y]": "3084BL_Fe[Y]",
    "3084BL PQC-41[Z]": "3084BL_Fe[Z]",
    "3124L PQC-9[X]": "3124L_PU[X]",
    "3124L PQC-9[Y]": "3124L_PU[Y]",
    "3124L PQC-9[Z]": "3124L_PU[Z]",
    "3124R PQC-9[X]": "3124R_PU[X]",
    "3124R PQC-9[Y]": "3124R_PU[Y]",
    "3124R PQC-9[Z]": "3124R_PU[Z]",
    "3125L PQC-9[X]": "3125L_PU[X]",
    "3125L PQC-9[Y]": "3125L_PU[Y]",
    "3125L PQC-9[Z]": "3125L_PU[Z]",
    "3125R PQC-9[X]": "3125R_PU[X]",
    "3125R PQC-9[Y]": "3125R_PU[Y]",
    "3125R PQC-9[Z]": "3125R_PU[Z]",
    "3126L PQC-9[X]": "3126L_PU[X]",
    "3126L PQC-9[Y]": "3126L_PU[Y]",
    "3126L PQC-9[Z]": "3126L_PU[Z]",
    "3126R PQC-9[X]": "3126R_PU[X]",
    "3126R PQC-9[Y]": "3126R_PU[Y]",
    "3126R PQC-9[Z]": "3126R_PU[Z]",
    "7002L PQC-3[X]": "7002L[X]",
    "7002L PQC-3[Y]": "7002L[Y]",
    "7002L PQC-3[Z]": "7002L[Z]",
    "7002R PQC-3[X]": "7002R[X]",
    "7002R PQC-3[Y]": "7002R[Y]",
    "7002R PQC-3[Z]": "7002R[Z]",
    "7005L PQC-3[X]": "7005L[X]",
    "7005L PQC-3[Y]": "7005L[Y]",
    "7005L PQC-3[Z]": "7005L[Z]",
    "7005R PQC-3[X]": "7005R[X]",
    "7005R PQC-3[Y]": "7005R[Y]",
    "7005R PQC-3[Z]": "7005R[Z]",
    "7006L PQC-3[X]": "7006L[X]",
    "7006L PQC-3[Y]": "7006L[Y]",
    "7006L PQC-3[Z]": "7006L[Z]",
    "7006R PQC-3[X]": "7006R[X]",
    "7006R PQC-3[Y]": "7006R[Y]",
    "7006R PQC-3[Z]": "7006R[Z]",
    "7007L PQC-3[X]": "7007L_5[X]",
    "7007L PQC-3[Y]": "7007L_5[Y]",
    "7007L PQC-3[Z]": "7007L_5[Z]",
    "7007R PQC-3[X]": "7007R_5[X]",
    "7007R PQC-3[Y]": "7007R_5[Y]",
    "7007R PQC-3[Z]": "7007R_5[Z]",
    "7012L PQC-3[X]": "7012L[X]",
    "7012L PQC-3[Y]": "7012L[Y]",
    "7012L PQC-3[Z]": "7012L[Z]",
    "7013L PQC-3[X]": "7013L_5[X]",
    "7013L PQC-3[Y]": "7013L_5[Y]",
    "7013L PQC-3[Z]": "7013L_5[Z]",
    "7022L[X]": "7022L_5[X]",
    "7022L[Y]": "7022L_5[Y]",
    "7022L[Z]": "7022L_5[Z]",
    "7022R[X]": "7022R_5[X]",
    "7022R[Y]": "7022R_5[Y]",
    "7022R[Z]": "7022R_5[Z]",
#################################################
    "7022L[X]": "7022L_543[X]",
    "7022L[Y]": "7022L_543[Y]",
    "7022L[Z]": "7022L_543[Z]",   
    "7022L[X]": "7022L_703[X]",
    "7022L[Y]": "7022L_703[Y]",
    "7022L[Z]": "7022L_703[Z]",
    "7022L[X]": "7022L_743[X]",
    "7022L[Y]": "7022L_743[Y]",
    "7022L[Z]": "7022L_743[Z]",
    "7022L[X]": "7022L_903[X]",
    "7022L[Y]": "7022L_903[Y]",
    "7022L[Z]": "7022L_903[Z]",    
    "7022R[X]": "7022R_543[X]",
    "7022R[Y]": "7022R_543[Y]",
    "7022R[Z]": "7022R_543[Z]",
    "7022R[X]": "7022R_703[X]",
    "7022R[Y]": "7022R_703[Y]",
    "7022R[Z]": "7022R_703[Z]",
    "7022R[X]": "7022R_743[X]",
    "7022R[Y]": "7022R_743[Y]",
    "7022R[Z]": "7022R_743[Z]",
    "7022R[X]": "7022R_903[X]",
    "7022R[Y]": "7022R_903[Y]",
    "7022R[Z]": "7022R_903[Z]",
###################################################
    "7035L[X]": "7035L_5[X]",
    "7035L[Y]": "7035L_5[Y]",
    "7035L[Z]": "7035L_5[Z]",
    "7206L PQC-3[X]": "7206L_5[X]",
    "7206L PQC-3[Y]": "7206L_5[Y]",
    "7206L PQC-3[Z]": "7206L_5[Z]",  
    "7206R PQC-3[X]": "7206R_5[X]",
    "7206R PQC-3[Y]": "7206R_5[Y]",
    "7206R PQC-3[Z]": "7206R_5[Z]",
    "7207L PQC-3[X]": "7207L_5[X]",
    "7207L PQC-3[Y]": "7207L_5[Y]",
    "7207L PQC-3[Z]": "7207L_5[Z]",
    "7207R PQC-3[X]": "7207R_5[X]",
    "7207R PQC-3[Y]": "7207R_5[Y]",
    "7207R PQC-3[Z]": "7207R_5[Z]",
    "9906XLD[X]": "9906XLD_5[X]",
    "9906XLD[Y]": "9906XLD_5[Y]",
    "9906XLD[Z]": "9906XLD_5[Z]",
    "9906XRD PQC-3[X]": "9906XRD_5[X]",
    "9906XRD PQC-3[Y]": "9906XRD_5[Y]",
    "9906XRD PQC-3[Z]": "9906XRD_5[Z]",
    "9907XLD PQC-3[X]": "9907XLD_5[X]",
    "9907XLD PQC-3[Y]": "9907XLD_5[Y]",
    "9907XLD PQC-3[Z]": "9907XLD_5[Z]",
    "9907XRD PQC-3[X]": "9907XRD_5[X]",
    "9907XRD PQC-3[Y]": "9907XRD_5[Y]",
    "9907XRD PQC-3[Z]": "9907XRD_5[Z]", 
    "9908XLD PQC-3[X]": "9908XLD_5[X]",
    "9908XLD PQC-3[Y]": "9908XLD_5[Y]",
    "9908XLD PQC-3[Z]": "9908XLD_5[Z]",
    "9908XRD PQC-3[X]": "9908XRD_5[X]",
    "9908XRD PQC-3[Y]": "9908XRD_5[Y]",
    "9908XRD PQC-3[Z]": "9908XRD_5[Z]",
    "9909XRD PQC-3[X]": "9909XRD_5[X]",
    "9909XRD PQC-3[Y]": "9909XRD_5[Y]",
    "9909XRD PQC-3[Z]": "9909XRD_5[Z]", 
    "9910XRD-[X]": "9910XRD_5[X]",
    "9910XRD-[Y]": "9910XRD_5[Y]",
    "9910XRD-[Z]": "9910XRD_5[Z]",
 ##################T2K10543###############################
    "9906XLD[X]": "9906XLD[X]",
    "9906XLD[Y]": "9906XLD[Y]",
    "9906XLD[Z]": "9906XLD[Z]",
    "9907XLD PQC-3[X]": "9907XLD[X]",
    "9907XLD PQC-3[Y]": "9907XLD[Y]",
    "9907XLD PQC-3[Z]": "9907XLD[Z]",
    "9908XLD PQC-3[X]": "9908XLD[X]",
    "9908XLD PQC-3[Y]": "9908XLD[Y]",
    "9908XLD PQC-3[Z]": "9908XLD[Z]",

    "9906XRD[X]": "9906XRD[X]",
    "9906XRD[Y]": "9906XRD[Y]",
    "9906XRD[Z]": "9906XRD[Z]",
    "9907XRD PQC-3[X]": "9907XRD[X]",
    "9907XRD PQC-3[Y]": "9907XRD[Y]",
    "9907XRD PQC-3[Z]": "9907XRD[Z]",
    "9908XRD PQC-3[X]": "9908XRD[X]",
    "9908XRD PQC-3[Y]": "9908XRD[Y]",
    "9908XRD PQC-3[Z]": "9908XRD[Z]",

    "9909XRD PQC-3[X]": "9909XRD[X]",
    "9909XRD PQC-3[Y]": "9909XRD[Y]",
    "9909XRD PQC-3[Z]": "9909XRD[Z]",

    "9910XRD[X]": "9910XRD[X]",
    "9910XRD[Y]": "9910XRD[Y]",
    "9910XRD[Z]": "9910XRD[Z]"
}
def map_axis(perceptron_axis):
    if perceptron_axis in FORCED_MAP:
        return FORCED_MAP[perceptron_axis]
    match = re.match(
        r"^(1100)([LR]\[[XYZ]\])$",
        perceptron_axis,
        re.IGNORECASE
    )
    if match:
        return f"3125{match.group(2)}"
    return perceptron_axis
# ESTADISTICAS TIPO PERCEPTRON
def calcular_estadisticas_perceptron(perceptron_vals, cmm_vals):
    perceptron_vals = np.asarray(perceptron_vals, dtype=float)
    cmm_vals = np.asarray(cmm_vals, dtype=float)
    # Eliminar NaN / infinitos
    mask = (
        np.isfinite(perceptron_vals) &
        np.isfinite(cmm_vals)
    )
    perceptron_vals = perceptron_vals[mask]
    cmm_vals = cmm_vals[mask]
    n = len(perceptron_vals)
    if n == 0:
        return None
    difference = cmm_vals - perceptron_vals
    adjustment = np.mean(difference)
    adjusted_perceptron = perceptron_vals + adjustment
    adjusted_difference = cmm_vals - adjusted_perceptron
    def estadisticas(valores):
        valores = np.asarray(valores, dtype=float)
        if len(valores) == 0:
            return {
                "Mean": np.nan,
                "6 Sigma": np.nan,
                "Minimum": np.nan,
                "Maximum": np.nan,
                "Range": np.nan
            }
        if len(valores) >= 2:
            std = np.std(valores, ddof=1)
        else:
            std = np.nan
        return {
            "Mean": np.mean(valores),
            "6 Sigma": std * 6 if not np.isnan(std) else np.nan,
            "Minimum": np.min(valores),
            "Maximum": np.max(valores),
            "Range": np.max(valores) - np.min(valores)
        }
    stats_perceptron = estadisticas(perceptron_vals)
    stats_cmm = estadisticas(cmm_vals)
    stats_difference = estadisticas(difference)
    stats_adjusted = estadisticas(adjusted_perceptron)
    stats_adjusted_difference = estadisticas(adjusted_difference)
    # CORRELACION
    if (
        n >= 2
        and np.std(perceptron_vals, ddof=1) > 0
        and np.std(cmm_vals, ddof=1) > 0
    ):
        correlation = np.corrcoef(
            perceptron_vals,
            cmm_vals
        )[0, 1]
    else:
        correlation = np.nan
    # T-TEST PAREADO PERCEPTRON vs CMM
    if n >= 2:
        try:
            t_test = stats.ttest_rel(
                perceptron_vals,
                cmm_vals
            ).pvalue
        except Exception:
            t_test = np.nan
    else:
        t_test = np.nan
    # F-TEST Compara las varianzas PERCEPTRON vs CMM
    if n >= 2:
        try:
            var_p = np.var(
                perceptron_vals,
                ddof=1
            )
            var_c = np.var(
                cmm_vals,
                ddof=1
            )
            if var_p > 0 and var_c > 0:
                if var_p >= var_c:
                    f_value = var_p / var_c
                else:
                    f_value = var_c / var_p
                df1 = n - 1
                df2 = n - 1
                # p-value bilateral
                p_one_tail = 1 - stats.f.cdf(
                    f_value,
                    df1,
                    df2
                )
                f_test = min(
                    1.0,
                    2 * p_one_tail
                )
            else:
                f_test = np.nan
        except Exception:
            f_test = np.nan
    else:
        f_test = np.nan
    return {
        "n": n,
        "PERCEPTRON": stats_perceptron,
        "CMM": stats_cmm,
        "Difference": stats_difference,
        "Adjusted PERCEPTRON": stats_adjusted,
        "Adjusted Difference": stats_adjusted_difference,
        "Adjustment": adjustment,
        "Correlation": correlation,
        "T-Test": t_test,
        "F-Test": f_test
    }
# 📁 SUBIDA DE ARCHIVOS
col_cmm, col_perceptron = st.columns(2)
with col_cmm:
    st.markdown("""
    <div class="section-title">
        📁 Archivo CMM
    </div>
    """, unsafe_allow_html=True)
    archivos_cmm = st.file_uploader(
        "Carga hasta 9 archivos TXT CMM",
        type=["txt"],
        accept_multiple_files=True,
        key="cmm"
    )
with col_perceptron:
    st.markdown("""
    <div class="section-title">
        📁 Archivos PERCEPTRON
    </div>
    """, unsafe_allow_html=True)
    archivos_perceptron = st.file_uploader(
        "Carga hasta 9 archivos TXT Perceptron",
        type=["txt"],
        accept_multiple_files=True,
        key="perceptron"
    )
# --- VALIDACIÓN DE CANTIDAD ---
if len(archivos_perceptron) > 20:
    st.error("⚠️ Puedes cargar máximo 20 archivos PERCEPTRON.")
    st.stop()
if len(archivos_cmm) > 20:
    st.error("⚠️ Puedes cargar máximo 20 archivos CMM.")
    st.stop()

# --- PROCESAMIENTO ---
if archivos_perceptron and archivos_cmm:
    # Procesar todos los archivos PERCEPTRON
    perceptron_dfs = []
    for archivo in archivos_perceptron:
        df_tmp, puntos_perceptron  = procesar_archivo(archivo, "perceptron")
        if df_tmp is not None and not df_tmp.empty:
            perceptron_dfs.append(df_tmp)
        ##st.write(f"### 📄 PERCEPTRON: {archivo.name}")
        ##st.write("Puntos detectados:")
        ##st.write(puntos_perceptron)

            
    # Procesar todos los archivos CMM
    cmm_dfs = []
    for archivo in archivos_cmm:
        df_tmp, _ = procesar_archivo(archivo, "cmm")
        if df_tmp is not None and not df_tmp.empty:
            cmm_dfs.append(df_tmp)
    if not perceptron_dfs:
        st.error("⚠️ Ningún archivo PERCEPTRON contiene mediciones válidas.")
        st.stop()
    if not cmm_dfs:
        st.error("⚠️ Ningún archivo CMM contiene mediciones válidas.")
        st.stop()
    df_perceptron = pd.concat(perceptron_dfs, ignore_index=True, sort=False)
    df_cmm = pd.concat(cmm_dfs, ignore_index=True, sort=False)
    
    ##st.write("### 🔍 Columnas CMM detectadas")
    #3 st.write(df_cmm.columns.tolist())
    ##st.success(
    ##    f"✅ Procesados {len(perceptron_dfs)} archivos PERCEPTRON y "
    ##   f"{len(cmm_dfs)} archivos CMM.") 
    ###''''''
    df_perceptron["JSN"] = df_perceptron["JSN"].astype(str).str.strip()
    df_cmm["JSN"] = df_cmm["JSN"].astype(str).str.strip()
    jsn_validos = sorted(
        set(df_perceptron["JSN"]).intersection(set(df_cmm["JSN"]))
    )
    if not jsn_validos:
        st.error(
            "⚠️ No se encontró coincidencia de JSN entre Perceptron y CMM. "
            "El CMM se identifica mediante TRACEFIELD JSN."
        )
        st.stop()
    df_match = pd.DataFrame({"JSN": jsn_validos})
    df_perceptron = df_perceptron[
        df_perceptron["JSN"].isin(jsn_validos)
    ].reset_index(drop=True)
    df_cmm = df_cmm[
        df_cmm["JSN"].isin(jsn_validos)
    ].reset_index(drop=True)
    nombre_archivo = archivos_perceptron[0].name.replace(".txt", "")
    if "_" in nombre_archivo:
        nombre_sin_fecha = nombre_archivo.split("_", 1)[1]
    else:
        nombre_sin_fecha = nombre_archivo
    partes = nombre_sin_fecha.split("_")
    if "Front" in partes:
        idx_front = partes.index("Front")
        station_name = "_".join(partes[:idx_front + 2])
        model_name = (
            "_".join(partes[idx_front + 2:])
            if len(partes) > idx_front + 2
            else "UNKNOWN"
        )
    else:
        station_name = nombre_sin_fecha
        model_name = "UNKNOWN"


    # ============================================================
    # EMPAREJAMIENTO MANUAL MULTIPLE POR PUNTO COMPLETO (X/Y/Z)
    # ============================================================

    def obtener_grupos_ejes(columnas):
        grupos = {}
        for columna in columnas:
            coincidencia = re.match(r"^(.*)\[([XYZ])\]$", str(columna).strip(), re.IGNORECASE)
            if coincidencia:
                base = coincidencia.group(1).strip()
                eje = coincidencia.group(2).upper()
                grupos.setdefault(base, {})[eje] = columna
        return {
            base: ejes for base, ejes in grupos.items()
            if all(eje in ejes for eje in ["X", "Y", "Z"])
        }

    grupos_PERCEPTRON = obtener_grupos_ejes(df_perceptron.columns)
    grupos_cmm = obtener_grupos_ejes(df_cmm.columns)

    if not grupos_PERCEPTRON:
        st.error("No se detectaron puntos PERCEPTRON que tengan los tres ejes X, Y y Z.")
        st.stop()
    if not grupos_cmm:
        st.error("No se detectaron puntos CMM que tengan los tres ejes X, Y y Z.")
        st.stop()

    opciones_PERCEPTRON = sorted(grupos_PERCEPTRON.keys())
    opciones_cmm = sorted(grupos_cmm.keys())

    # Crear sugerencias iniciales con FORCED_MAP, pero permitir corregirlas.
    sugerencias = []
    for cmm_eje, PERCEPTRON_eje in FORCED_MAP.items():
        mc = re.match(r"^(.*)\[([XYZ])\]$", str(cmm_eje).strip())
        mp = re.match(r"^(.*)\[([XYZ])\]$", str(PERCEPTRON_eje).strip())
        if not mc or not mp:
            continue
        base_cmm = mc.group(1).strip()
        base_PERCEPTRON = mp.group(1).strip()
        if base_cmm in grupos_cmm and base_PERCEPTRON in grupos_PERCEPTRON:
            par = (base_PERCEPTRON, base_cmm)
            if par not in sugerencias:
                sugerencias.append(par)

    # Si no hay sugerencias, iniciar con una fila vacía.
    if not sugerencias:
        sugerencias = [("", "")]

    df_lista_inicial = pd.DataFrame(
        sugerencias,
        columns=["Punto PERCEPTRON", "Punto CMM"]
    )

    # Panel destacado para el match manual. Se muestra antes de los cálculos.
    with st.container(border=True):
        st.markdown("""
        <div style="background:linear-gradient(135deg,#fff8df,#ffffff);
                    border-left:8px solid #e0a800;border-radius:12px;
                    padding:18px 22px;margin:0 0 16px 0;">
            <div style="font-size:13px;font-weight:800;letter-spacing:1.2px;
                        color:#9a6b00;margin-bottom:5px;">PASO 1 · CONFIGURACIÓN OBLIGATORIA</div>
            <div style="font-size:26px;font-weight:800;color:#202938;">
                🔗 MATCH MANUAL DE PUNTOS PERCEPTRON ↔ CMM
            </div>
            <div style="font-size:15px;color:#4b5563;margin-top:8px;">
                Relaciona cada punto PERCEPTRON con su equivalente CMM antes de ejecutar la comparación.
                Los ejes X, Y y Z se vinculan automáticamente.
            </div>
        </div>
        """, unsafe_allow_html=True)
        st.info(
            "**Cómo usarlo:** selecciona el punto PERCEPTRON y el punto CMM en cada fila. "
            "Puedes modificar las sugerencias, agregar varias filas y relacionar tantos puntos como necesites."
        )

        # Agregar equivalencias desde la parte superior. Los selectbox permiten
        # escribir para buscar rápidamente entre los puntos disponibles.
        if "equivalencias_manual_data" not in st.session_state:
            st.session_state["equivalencias_manual_data"] = df_lista_inicial.copy()
        if "equivalencias_manual_version" not in st.session_state:
            st.session_state["equivalencias_manual_version"] = 0
        if "comparacion_confirmada" not in st.session_state:
            st.session_state["comparacion_confirmada"] = False

        st.markdown("### ➕ Agregar puntos manualmente")
        col_PERCEPTRON, col_cmm, col_agregar = st.columns([2, 2, 1])
        with col_PERCEPTRON:
            nuevo_PERCEPTRON = st.selectbox(
                "Buscar punto PERCEPTRON",
                options=[""] + opciones_PERCEPTRON,
                index=0,
                key="nuevo_PERCEPTRON_manual",
                help="Escribe el nombre o número del punto para filtrarlo."
            )
        with col_cmm:
            nuevo_cmm = st.selectbox(
                "Buscar punto CMM",
                options=[""] + opciones_cmm,
                index=0,
                key="nuevo_cmm_manual",
                help="Escribe el nombre o número del punto para filtrarlo."
            )
        with col_agregar:
            st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
            agregar_puntos = st.button(
                "➕ Agregar",
                use_container_width=True,
                key="agregar_equivalencia_manual"
            )

        if agregar_puntos:
            if not nuevo_PERCEPTRON or not nuevo_cmm:
                st.warning("Selecciona un punto PERCEPTRON y un punto CMM para agregarlos.")
            else:
                actual = st.session_state["equivalencias_manual_data"].copy()
                if (actual["Punto PERCEPTRON"] == nuevo_PERCEPTRON).any():
                    st.warning("Ese punto PERCEPTRON ya está agregado.")
                elif (actual["Punto CMM"] == nuevo_cmm).any():
                    st.warning("Ese punto CMM ya está agregado.")
                else:
                    nueva_fila = pd.DataFrame([{
                        "Punto PERCEPTRON": nuevo_PERCEPTRON,
                        "Punto CMM": nuevo_cmm
                    }])
                    st.session_state["equivalencias_manual_data"] = pd.concat(
                        [actual, nueva_fila], ignore_index=True
                    )
                    # Al agregar una equivalencia, se requiere confirmar
                    # nuevamente la lista completa antes de comparar.
                    st.session_state["comparacion_confirmada"] = False
                    st.session_state["equivalencias_manual_version"] += 1
                    st.rerun()

        st.caption("Selecciona los puntos en los buscadores de arriba y presiona Agregar. También puedes corregir las equivalencias existentes en la tabla.")

        with st.form("form_equivalencias_manual"):
            df_lista_editable = st.data_editor(
                st.session_state["equivalencias_manual_data"],
                column_config={
                    "Punto PERCEPTRON": st.column_config.SelectboxColumn(
                        "Punto PERCEPTRON",
                        options=[""] + opciones_PERCEPTRON,
                        required=False
                    ),
                    "Punto CMM": st.column_config.SelectboxColumn(
                        "Punto CMM",
                        options=[""] + opciones_cmm,
                        required=False
                    )
                },
                num_rows="fixed",
                hide_index=True,
                use_container_width=True,
                key="lista_equivalencias_manual_" + str(st.session_state["equivalencias_manual_version"])
            )
            confirmar_comparacion = st.form_submit_button(
                "✅ CONFIRMAR MATCH Y EJECUTAR COMPARACIÓN",
                type="primary",
                use_container_width=True
            )

    # El submit del formulario solo vale True durante un rerun. Guardamos
    # la confirmación y la tabla en session_state para que los selectbox
    # de estadísticas puedan cambiar sin cerrar los resultados.
    if confirmar_comparacion:
        st.session_state["equivalencias_manual_data"] = df_lista_editable.copy()
        st.session_state["comparacion_confirmada"] = True
    else:
        df_lista_editable = st.session_state["equivalencias_manual_data"].copy()

    if not st.session_state.get("comparacion_confirmada", False):
        st.warning("Primero completa y confirma el MATCH MANUAL. Los cálculos y resultados aparecerán después de confirmar las equivalencias.")
        st.stop()

    # Eliminar filas incompletas y duplicadas antes de comparar.
    df_equivalencias = df_lista_editable.copy()
    df_equivalencias["Punto PERCEPTRON"] = df_equivalencias["Punto PERCEPTRON"].fillna("").astype(str).str.strip()
    df_equivalencias["Punto CMM"] = df_equivalencias["Punto CMM"].fillna("").astype(str).str.strip()
    df_equivalencias = df_equivalencias[
        (df_equivalencias["Punto PERCEPTRON"] != "") &
        (df_equivalencias["Punto CMM"] != "")
    ].drop_duplicates().reset_index(drop=True)

    # Validar que no se asigne el mismo punto dos veces.
    duplicados_PERCEPTRON = df_equivalencias["Punto PERCEPTRON"].duplicated(keep=False)
    duplicados_cmm = df_equivalencias["Punto CMM"].duplicated(keep=False)

    if duplicados_PERCEPTRON.any() or duplicados_cmm.any():
        st.error(
            "Hay puntos repetidos en la lista. Cada punto PERCEPTRON y cada punto "
            "CMM debe aparecer una sola vez. Corrige los duplicados para continuar."
        )
        st.stop()

    ejes_mapeados = []
    for _, equivalencia in df_equivalencias.iterrows():
        base_PERCEPTRON = equivalencia["Punto PERCEPTRON"]
        base_cmm = equivalencia["Punto CMM"]
        for eje in ["X", "Y", "Z"]:
            ejes_mapeados.append((
                grupos_PERCEPTRON[base_PERCEPTRON][eje],
                grupos_cmm[base_cmm][eje]
            ))

    df_axes = pd.DataFrame(
        ejes_mapeados,
        columns=["Perceptron-Axis", "CMM-Axis"]
    ).drop_duplicates()

    st.metric("Puntos completos seleccionados", len(df_equivalencias))
    if df_equivalencias.empty:
        st.warning("Agrega al menos una equivalencia completa para habilitar la comparación.")
        st.stop()

    st.write("### Ejes que se compararán")
    st.dataframe(df_axes, use_container_width=True, hide_index=True)

    # Mantener SOLO los puntos seleccionados por el usuario.
    puntos_perceptron = df_axes["Perceptron-Axis"].tolist()
    puntos_cmm = df_axes["CMM-Axis"].tolist()

    columnas_perceptron = ["PSN", "JSN", "Fecha", "Hora"] + [
        p for p in puntos_perceptron if p in df_perceptron.columns
    ]
    columnas_cmm = ["PSN", "JSN", "Fecha", "Hora"] + [
        p for p in puntos_cmm if p in df_cmm.columns
    ]
    columnas_perceptron = list(dict.fromkeys(columnas_perceptron))
    columnas_cmm = list(dict.fromkeys(columnas_cmm))

    df_perceptron = df_perceptron[columnas_perceptron].copy()
    df_cmm = df_cmm[columnas_cmm].copy()

    st.success(
        f"Lista validada: {len(df_equivalencias)} puntos completos "
        f"({len(df_axes)} ejes) listos para comparar."
    )

    # --- Cálculo de correlaciones ---

    df_merge = pd.merge(
        df_perceptron, df_cmm,
        on="JSN", suffixes=("_perceptron", "_cmm")
    )

    correlacion_data = []

    for perceptron_eje, cmm_eje in df_axes.values:

        # Intentar primero columnas sin sufijo
        col_perceptron_1 = perceptron_eje
        col_cmm_1 = cmm_eje

        # Intentar columnas con sufijo del merge
        col_perceptron_2 = f"{perceptron_eje}_perceptron"
        col_cmm_2 = f"{cmm_eje}_cmm"

        # Determinar cuáles columnas existen en df_merge
        if col_perceptron_1 in df_merge.columns and col_cmm_1 in df_merge.columns:
            col_perceptron = col_perceptron_1
            col_cmm = col_cmm_1
        elif col_perceptron_2 in df_merge.columns and col_cmm_2 in df_merge.columns:
            col_perceptron = col_perceptron_2
            col_cmm = col_cmm_2
        else:
            # Si no existe ninguna forma, saltar eje
            continue

        tmp = df_merge[[col_perceptron, col_cmm]].copy()

        tmp[col_perceptron] = pd.to_numeric(tmp[col_perceptron], errors="coerce")
        tmp[col_cmm] = pd.to_numeric(tmp[col_cmm], errors="coerce")

        tmp = tmp.dropna()

        if len(tmp) < 1:
            continue

        perceptron_vals = tmp[col_perceptron].values
        cmm_vals = tmp[col_cmm].values

        perceptron_mean = np.mean(perceptron_vals)
        cmm_mean = np.mean(cmm_vals)

        if len(tmp) < 2 or np.std(perceptron_vals) == 0 or np.std(cmm_vals) == 0:
            correlation = np.nan
        else:
            correlation = np.corrcoef(
                perceptron_vals, cmm_vals
            )[0, 1]
        #sigma6 = np.std(perceptron_vals) * 6
        sigma6 = np.std(perceptron_vals, ddof=1) * 6
        offset_calc = cmm_mean - perceptron_mean

        resultado_stats = calcular_estadisticas_perceptron(
            perceptron_vals,
            cmm_vals
        )

        correlacion_data.append([
            perceptron_eje,
            cmm_eje,
            round(perceptron_mean, 3),
            round(cmm_mean, 3),
            round(correlation, 3),
            round(sigma6, 3),
            round(offset_calc, 3),
            round(resultado_stats["T-Test"], 4)
                if not np.isnan(resultado_stats["T-Test"])
                else np.nan,
            round(resultado_stats["F-Test"], 4)
                if not np.isnan(resultado_stats["F-Test"])
                else np.nan
])

 
 
    df_correlacion = pd.DataFrame(
        correlacion_data,
        columns=[
        "Perceptron-Axis",
        "CMM-Axis",
        "Perceptron-Mean",
        "CMM-Mean",
        "Correlation",
        "6Sigma",
        "Calculated-Offset",
        "T-Test",
        "F-Test"
        ]
    )
 
    def colorear_correlacion(val):
        if isinstance(val, (int, float)):
            if val >= 0.7:
                return 'background-color: #47FF47; color: #000000; font-weight: 600;'
            elif val >= 0.69:
                return 'background-color: #FFFD00; color: #000000; font-weight: 600;'
        return 'color: #2b2b2b;'
 
    def colorear_offset(val):
        if isinstance(val, (int, float)):
            if abs(val) > 1:
                return 'background-color: #FF0000; color: #2b2b2b; font-weight: 600;'
            elif abs(val) > 0.5:
                return 'background-color: #FFFD00; color: #2b2b2b; font-weight: 600;'
        return 'color: #2b2b2b;'
    
    df_correlacion_styled = (
        df_correlacion.style
        .apply(lambda col: col.map(colorear_correlacion) if col.name == "Correlation" else [""]*len(col), axis=0)
        .apply(lambda col: col.map(colorear_offset) if col.name == "Calculated-Offset" else [""]*len(col), axis=0)
        .set_table_styles([
            {'selector': 'th', 'props': [('background-color', '#2b2b2b'),
                                        ('color', "#2b2b2b"),
                                        ('font-weight', 'bold'),
                                        ('text-align', 'center'),
                                        ('padding', '8px')]},
            {'selector': 'td', 'props': [('background-color', '#1e1e1e'),
                                        ('color', "#2b2b2b"),
                                        ('text-align', 'center'),
                                        ('padding', '8px')]},
            {'selector': 'tbody tr:hover', 'props': [('background-color', '#333333')]},
            {'selector': 'table', 'props': [('border-radius', '10px'),
                                        ('overflow', 'hidden'),
                                        ('border', '1px solid #444')]}
        ])
    )

    st.subheader("📈 Correlación")
    st.dataframe(df_correlacion_styled, use_container_width=True)

    # ============================================================
    # ESTADISTICAS DETALLADAS TIPO PERCEPTRON
    # ============================================================

    st.subheader("📊 Statistics")

    # Lista de puntos disponibles
    puntos_disponibles = df_axes["Perceptron-Axis"].tolist()

    if puntos_disponibles:

        punto_seleccionado = st.selectbox(
            "Selecciona el punto para ver sus estadísticas:",
            puntos_disponibles
        )

        # Buscar el CMM correspondiente
        fila_mapping = df_axes[
            df_axes["Perceptron-Axis"] == punto_seleccionado
        ]

        if not fila_mapping.empty:

            cmm_eje = fila_mapping.iloc[0]["CMM-Axis"]

            # ----------------------------------------------------
            # Buscar columnas en el merge
            # ----------------------------------------------------

            col_p = None
            col_c = None

            posibles_p = [
                punto_seleccionado,
                f"{punto_seleccionado}_perceptron"
            ]

            posibles_c = [
                cmm_eje,
                f"{cmm_eje}_cmm"
            ]

            for columna in posibles_p:
                if columna in df_merge.columns:
                    col_p = columna
                    break

            for columna in posibles_c:
                if columna in df_merge.columns:
                    col_c = columna
                    break

            if col_p and col_c:

                tmp_stats = df_merge[
                    [col_p, col_c]
                ].copy()

                tmp_stats[col_p] = pd.to_numeric(
                    tmp_stats[col_p],
                    errors="coerce"
                )

                tmp_stats[col_c] = pd.to_numeric(
                    tmp_stats[col_c],
                    errors="coerce"
                )

                tmp_stats = tmp_stats.dropna()

                perceptron_vals = tmp_stats[col_p].to_numpy()
                cmm_vals = tmp_stats[col_c].to_numpy()

                resultado_stats = calcular_estadisticas_perceptron(
                    perceptron_vals,
                    cmm_vals
                )

                if resultado_stats:

                    # ------------------------------------------------
                    # TABLA DE ESTADISTICAS
                    # ------------------------------------------------

                    df_stats = pd.DataFrame({

                        "Statistics": [
                            "Mean",
                            "6 Sigma",
                            "Minimum",
                            "Maximum",
                            "Range"
                        ],

                        "PERCEPTRON": [
                            resultado_stats["PERCEPTRON"]["Mean"],
                            resultado_stats["PERCEPTRON"]["6 Sigma"],
                            resultado_stats["PERCEPTRON"]["Minimum"],
                            resultado_stats["PERCEPTRON"]["Maximum"],
                            resultado_stats["PERCEPTRON"]["Range"]
                        ],

                        "CMM": [
                            resultado_stats["CMM"]["Mean"],
                            resultado_stats["CMM"]["6 Sigma"],
                            resultado_stats["CMM"]["Minimum"],
                            resultado_stats["CMM"]["Maximum"],
                            resultado_stats["CMM"]["Range"]
                        ],

                        "Difference": [
                            resultado_stats["Difference"]["Mean"],
                            resultado_stats["Difference"]["6 Sigma"],
                            resultado_stats["Difference"]["Minimum"],
                            resultado_stats["Difference"]["Maximum"],
                            resultado_stats["Difference"]["Range"]
                        ],

                        "Adjusted PERCEPTRON": [
                            resultado_stats["Adjusted PERCEPTRON"]["Mean"],
                            resultado_stats["Adjusted PERCEPTRON"]["6 Sigma"],
                            resultado_stats["Adjusted PERCEPTRON"]["Minimum"],
                            resultado_stats["Adjusted PERCEPTRON"]["Maximum"],
                            resultado_stats["Adjusted PERCEPTRON"]["Range"]
                        ],

                        "Adjusted Difference": [
                            resultado_stats["Adjusted Difference"]["Mean"],
                            resultado_stats["Adjusted Difference"]["6 Sigma"],
                            resultado_stats["Adjusted Difference"]["Minimum"],
                            resultado_stats["Adjusted Difference"]["Maximum"],
                            resultado_stats["Adjusted Difference"]["Range"]
                        ]
                    })

                    # ------------------------------------------------
                    # MOSTRAR TABLA
                    # ------------------------------------------------

                    st.dataframe(
                        df_stats.style.format(
                            {
                                "PERCEPTRON": "{:.4f}",
                                "CMM": "{:.4f}",
                                "Difference": "{:.4f}",
                                "Adjusted PERCEPTRON": "{:.4f}",
                                "Adjusted Difference": "{:.4f}"
                            }
                        ),
                        use_container_width=True,
                        hide_index=True
                    )

                    # ------------------------------------------------
                    # DATOS ESTADISTICOS
                    # ------------------------------------------------

                    col1, col2, col3 = st.columns(3)

                    with col1:

                        st.metric(
                            "Correlation Coefficient",
                            f"{resultado_stats['Correlation']:.4f}"
                            if not np.isnan(resultado_stats["Correlation"])
                            else "N/A"
                        )

                    with col2:

                        st.metric(
                            "T-Test",
                            f"{resultado_stats['T-Test']:.4f}"
                            if not np.isnan(resultado_stats["T-Test"])
                            else "N/A"
                        )

                    with col3:

                        st.metric(
                            "F-Test",
                            f"{resultado_stats['F-Test']:.4f}"
                            if not np.isnan(resultado_stats["F-Test"])
                            else "N/A"
                        )

                    # 📈 Gráfica PERCEPTRON vs CMM

                    st.markdown("### 📈 PERCEPTRON vs CMM")

                    df_grafica = pd.DataFrame({
                        "Medición": range(1, len(perceptron_vals) + 1),
                        "PERCEPTRON": perceptron_vals,
                        "CMM": cmm_vals
                    })

                    media_PERCEPTRON = np.mean(perceptron_vals)
                    media_cmm = np.mean(cmm_vals)

                    fig = go.Figure()

                    # PERCEPTRON - AZUL
                    fig.add_trace(go.Scatter(
                        x=df_grafica["Medición"],
                        y=df_grafica["PERCEPTRON"],
                        mode="lines+markers",
                        name="PERCEPTRON",
                        line=dict(color="blue", width=3),
                        marker=dict(size=7)
                    ))

                    # CMM - ROJO
                    fig.add_trace(go.Scatter(
                        x=df_grafica["Medición"],
                        y=df_grafica["CMM"],
                        mode="lines+markers",
                        name="CMM",
                        line=dict(color="red", width=3),
                        marker=dict(size=7)
                    ))

                    # MEDIA PERCEPTRON
                    fig.add_hline(
                        y=media_PERCEPTRON,
                        line_dash="dash",
                        line_color="blue",
                        line_width=2,
                        annotation_text=f"Media PERCEPTRON = {media_PERCEPTRON:.3f}",
                        annotation_position="top left"
                    )

                    # MEDIA CMM
                    fig.add_hline(
                        y=media_cmm,
                        line_dash="dash",
                        line_color="red",
                        line_width=2,
                        annotation_text=f"Media CMM = {media_cmm:.3f}",
                        annotation_position="bottom left"
                    )

                    fig.update_layout(
                        height=500,
                        margin=dict(
                            l=60,
                            r=60,
                            t=50,
                            b=60
                        ),
                        xaxis_title="Medición",
                        yaxis_title="Valor",
                        autosize=True,
                        legend=dict(
                            orientation="h",
                            yanchor="bottom",
                            y=1.02,
                            xanchor="center",
                            x=0.5
                        )
                    )

                    # ============================================================
                    # CENTRAR GRAFICA
                    # ============================================================

                    espacio_izquierdo, centro, espacio_derecho = st.columns(
                        [1, 5, 1]
                    )

                    with centro:
                        st.plotly_chart(
                            fig,
                            use_container_width=True
                        )
                    # ------------------------------------------------
                    # ADJUSTMENT
                    # ------------------------------------------------

                    st.info(
                        f"**Adjustment:** "
                        f"{resultado_stats['Adjustment']:.4f}   |   "
                        f"**N:** {resultado_stats['n']} mediciones"
                    )

                    # ------------------------------------------------
                    # TABLA DE VALORES USADOS
                    # ------------------------------------------------

                    with st.expander(
                        "🔎 Ver valores utilizados para el cálculo"
                    ):

                        df_detalle = pd.DataFrame({

                            "PERCEPTRON": perceptron_vals,

                            "CMM": cmm_vals,

                            "Difference":
                                cmm_vals - perceptron_vals,

                            "Adjusted PERCEPTRON":
                                perceptron_vals +
                                resultado_stats["Adjustment"],

                            "Adjusted Difference":
                                cmm_vals -
                                (
                                    perceptron_vals +
                                    resultado_stats["Adjustment"]
                                )
                        })

                        st.dataframe(
                            df_detalle.style.format(
                                "{:.4f}"
                            ),
                            use_container_width=True,
                            hide_index=True
                        )
 
 
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_perceptron.to_excel(writer, index=False, sheet_name="Perceptron")
        df_cmm.to_excel(writer, index=False, sheet_name="CMM")
        df_match.to_excel(writer, index=False, sheet_name="Match_JSN")
        df_equivalencias.to_excel(writer, index=False, sheet_name="Equivalencias")
        df_axes.to_excel(writer, index=False, sheet_name="Eje-Mapping")
        df_correlacion.to_excel(writer, index=False, sheet_name="Correlacion")

    buffer.seek(0)
    wb = openpyxl.load_workbook(buffer)
    ws = wb["Correlacion"]

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=5, max_col=5):
        for cell in row:
            if cell.value is not None:
                if cell.value >= 0.7:
                    cell.fill = PatternFill(start_color="47FF47", end_color="47FF47", fill_type="solid")
                elif cell.value >= 0.69:
                    cell.fill = PatternFill(start_color="FFFD00", end_color="FFFD00", fill_type="solid")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=7, max_col=7):
        for cell in row:
            if cell.value is not None:
                if abs(cell.value) > 1:
                    cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                elif abs(cell.value) > 0.5:
                    cell.fill = PatternFill(start_color="FFFD00", end_color="FFFD00", fill_type="solid")

    mean_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    for col in [3, 4]:
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col, max_col=col):
            for cell in row:
                if cell.value is not None:
                    cell.fill = mean_fill

    excel_buffer = io.BytesIO()
    wb.save(excel_buffer)
    excel_buffer.seek(0)
 
    st.download_button(
        label="📥 Descargar Excel completo coloreado",
        data=excel_buffer,
        file_name="Mediciones_Percepton_Completo_Coloreado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
 
    # ---------------- Preparar datos ----------------
    df_correlacion["Checkpoint"] = df_correlacion["Perceptron-Axis"].str.extract(r"(^\d+[LR])")
    df_correlacion["Axis"] = df_correlacion["Perceptron-Axis"].str.extract(r"\[([XYZ])\]")

    tabla_offsets = (
        df_correlacion[["Checkpoint", "Axis", "Calculated-Offset"]]
        .rename(columns={"Calculated-Offset": "OFFSET"})
    )

    tabla_offsets["OFFSET"] = tabla_offsets["OFFSET"].round(3)


    # ---------------- Tabla editable ----------------
    st.subheader("Editar OFFSET")

    tabla_editada = st.data_editor(
        tabla_offsets,
        column_config={
            "Checkpoint": st.column_config.TextColumn(disabled=True),
            "Axis": st.column_config.TextColumn(disabled=True),
            "OFFSET": st.column_config.NumberColumn(
                format="%.3f",
                step=0.001
            )
        },
        hide_index=True,
        use_container_width=True
    )


    # ---------------- Generar XML ----------------
    def generar_xml(tabla, station_name, model_name):

        gauge = ET.Element("GAUGE")
        station = ET.SubElement(gauge, "STATION")
        ET.SubElement(station, "NAME").text = station_name

        model = ET.SubElement(station, "MODEL")
        ET.SubElement(model, "NAME").text = model_name

        for checkpoint_name, group in tabla.groupby("Checkpoint"):

            checkpoint = ET.SubElement(model, "CHECKPOINT")
            ET.SubElement(checkpoint, "NAME").text = checkpoint_name

            for _, row in group.iterrows():

                axis_node = ET.SubElement(checkpoint, "AXIS")
                ET.SubElement(axis_node, "NAME").text = row["Axis"]
                ET.SubElement(axis_node, "OFFSET").text = str(row["OFFSET"])

            axis_node = ET.SubElement(checkpoint, "AXIS")
            ET.SubElement(axis_node, "NAME").text = "Diameter"
            ET.SubElement(axis_node, "OFFSET").text = "0"

        return ET.tostring(gauge, encoding="utf-8").decode("utf-8")


    xml_data = generar_xml(
        tabla_editada,
        station_name,
        model_name
    )


    # Vista previa
    st.code(xml_data, language="xml")


    # Descargar
    st.download_button(
        "📥 Descargar XML Editado",
        xml_data,
        "Comparacion_Perceptron_Editado.xml",
        "application/xml"
    )
