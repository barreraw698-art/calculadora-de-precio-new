import streamlit as st
import pandas as pd
import numpy as np
import io

st.set_page_config(page_title="Calculadora de Precios NEW", layout="centered")

st.title("Calculadora de Precios — NEW")

st.markdown("""
App web para calcular precio, precio con descuento y ganancia.
Sube tu Excel o ingresa los valores manualmente.
""")

def buscar_valor_por_palabra(df, keywords):
    kw_lower = [k.lower() for k in keywords]
    for r in range(df.shape[0]):
        for c in range(df.shape[1]):
            cell = df.iat[r, c]
            if isinstance(cell, str) and any(k in cell.lower() for k in kw_lower):
                for c2 in range(c+1, df.shape[1]):
                    val = df.iat[r, c2]
                    if pd.notna(val) and isinstance(val, (int, float, np.number)):
                        return float(val)
                for c2 in range(0, c):
                    val = df.iat[r, c2]
                    if pd.notna(val) and isinstance(val, (int, float, np.number)):
                        return float(val)
    return None

uploaded_file = st.file_uploader("Sube un archivo Excel", type=["xlsx","xls","csv"])

if uploaded_file:
    if uploaded_file.name.endswith(".csv"):
        df = pd.read_csv(uploaded_file, header=None)
    else:
        df = pd.read_excel(uploaded_file, sheet_name=0, header=None)
    st.dataframe(df.head())
else:
    df = None

# ------------------------------
#  VALORES MANUALES
# ------------------------------

st.sidebar.header("Valores Manuales")

costo = st.sidebar.number_input("Costo", value=0.0)
porcentaje = st.sidebar.number_input("Porcentaje (0.75 = 75%)", value=0.75)
descuento = st.sidebar.number_input("Descuento (0.20 = 20%)", value=0.0)
tasa_bcv = st.sidebar.number_input("Tasa BCV", value=1.0)

# ------------------------------
#   CÁLCULOS
# ------------------------------

if porcentaje == 0:
    st.error("⚠ El porcentaje NO puede ser 0.")
else:
    precio = costo / porcentaje
    precio_descuento = precio * (1 - descuento)
    ganancia = precio - costo
    precio_bss = precio * tasa_bcv

    st.subheader("Resultados")
    st.metric("Precio (USD)", f"{precio:,.2f}")
    st.metric("Precio con descuento (USD)", f"{precio_descuento:,.2f}")
    st.metric("Ganancia (USD)", f"{ganancia:,.2f}")
    st.metric("Precio en Bs", f"{precio_bss:,.2f}")

    result = pd.DataFrame({
        "Costo": [costo],
        "Porcentaje aplicado": [porcentaje],
        "Descuento": [descuento],
        "Precio USD": [precio],
        "Precio con descuento USD": [precio_descuento],
        "Ganancia USD": [ganancia],
        "Tasa BCV": [tasa_bcv],
        "Precio Bs": [precio_bss],
    })

    to_write = io.BytesIO()
    with pd.ExcelWriter(to_write, engine="openpyxl") as writer:
        result.to_excel(writer, index=False)
    to_write.seek(0)

    st.download_button(
        "Descargar Excel",
        data=to_write,
        file_name="resultado_calculadora.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


