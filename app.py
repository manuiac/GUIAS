# -*- coding: utf-8 -*-
"""
GENERADOR DE GUÍAS DE DESPACHO  —  Interfaz web (Streamlit)
Para ejecutar:   streamlit run app.py
"""
import os
from datetime import date

import streamlit as st
import motor as m

st.set_page_config(page_title="Generador de Guías de Despacho",
                   page_icon="📦", layout="centered")
st.title("📦 Generador de Guías de Despacho")
st.caption(f"{m.NOMBRE_EMPRESA} — RUT {m.RUT_EMPRESA}")

if not os.path.exists(m.RUTA_PLANTILLA):
    st.error("No encuentro 'plantilla_guia.xlsx'. Debe estar en la misma carpeta que app.py.")
    st.stop()

# ---- Barra lateral: configuración ----
with st.sidebar:
    st.header("⚙️ Configuración")
    ultimo = m.leer_contador()
    st.info(f"Última guía generada: **N°{ultimo:02d}**")
    numero_inicial = st.number_input("Empezar a numerar desde:",
                                     min_value=1, value=ultimo + 1, step=1)
    fecha_global = st.date_input("Fecha por defecto (si la base no trae fecha):",
                                 value=date.today())
    st.divider()
    if st.button("🔄 Reiniciar contador a 0"):
        m.guardar_contador(0)
        st.success("Contador reiniciado. Recarga la página.")

# ---- Paso 1: subir base de datos ----
st.subheader("1️⃣ Sube tu base de datos")
archivo = st.file_uploader("Archivo Excel (.xlsx) o CSV con los insumos a despachar",
                           type=["xlsx", "xls", "csv"])

if archivo is None:
    st.info("Sube tu base de datos para comenzar. "
            "Puedes usar el archivo de ejemplo 'plantilla_base_datos.xlsx'.")
    st.stop()

try:
    df = m.cargar_base_datos(archivo)
except Exception as e:
    st.error(f"No pude leer el archivo. Revisa el formato. Detalle: {e}")
    st.stop()

if df.empty:
    st.warning("No encontré filas con 'Detalle'. Revisa que esa columna tenga datos.")
    st.stop()

# ---- Paso 2: previsualización ----
st.subheader("2️⃣ Revisa los datos leídos")
columnas = ["senores", "area", "centro", "direccion", "ciudad",
            "supervisor", "mes", "fecha", "detalle", "cantidad"]
nombres = {"senores": "Señor(es)", "area": "Área", "centro": "Centro de Costo",
           "direccion": "Dirección", "ciudad": "Ciudad", "supervisor": "Supervisor",
           "mes": "Mes", "fecha": "Fecha", "detalle": "Detalle", "cantidad": "Cantidad"}
st.dataframe(df[columnas].rename(columns=nombres),
             use_container_width=True, hide_index=True)

previa = m.construir_guias(df, numero_inicial, fecha_global)
n = len(previa)
st.success(f"Se generarán **{n} guía(s)**: desde **{m.texto_numero(numero_inicial)}** "
           f"hasta **{m.texto_numero(numero_inicial + n - 1)}**.")

# ---- Paso 3: generar ----
st.subheader("3️⃣ Genera las guías")
if st.button("✅ Generar guías", type="primary"):
    guias = m.construir_guias(df, numero_inicial, fecha_global)
    excel = [(f"Guia_N{g['numero']:02d}.xlsx", m.generar_excel(g)) for g in guias]
    st.session_state["resultado"] = {
        "excel": excel, "pdf": m.generar_pdf(guias),
        "desde": numero_inicial, "hasta": numero_inicial + len(guias) - 1,
    }
    m.guardar_contador(numero_inicial + len(guias) - 1)

# ---- Paso 4: descargar ----
if "resultado" in st.session_state:
    r = st.session_state["resultado"]
    st.subheader("4️⃣ Descarga")
    st.write(f"Listo ✅ — guías **{m.texto_numero(r['desde'])}** a **{m.texto_numero(r['hasta'])}**.")
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("⬇️ Descargar PDF (todas)", data=r["pdf"],
            file_name=f"Guias_N{r['desde']:02d}_a_N{r['hasta']:02d}.pdf",
            mime="application/pdf", use_container_width=True)
    with c2:
        if len(r["excel"]) == 1:
            nombre, datos = r["excel"][0]
            st.download_button("⬇️ Descargar Excel", data=datos, file_name=nombre,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True)
        else:
            st.download_button("⬇️ Descargar Excel (ZIP)", data=m.empaquetar_zip(r["excel"]),
                file_name=f"Guias_N{r['desde']:02d}_a_N{r['hasta']:02d}.zip",
                mime="application/zip", use_container_width=True)
