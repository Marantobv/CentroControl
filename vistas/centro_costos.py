from datetime import date

import streamlit as st

from logica.centro_costos import generar_reporte

st.title("🏢 Centro de Costos")
st.write("Sube los dos archivos y descarga el reporte.")

planificado = st.file_uploader(
    "1. Consolidado de Planificados (hoja 'Consolidado')", type="xlsx", key="cc_plan"
)
siol = st.file_uploader("2. Diarias SIOL (hoja 'Diarias')", type="xlsx", key="cc_siol")
nombre = st.text_input("Nombre del reporte", f"ReporteCCO_{date.today():%Y%m%d}", key="cc_nombre")

# Si cambian los archivos, se descarta el resultado anterior
archivos = (planificado and planificado.file_id, siol and siol.file_id)
if st.session_state.get("cc_archivos") != archivos:
    st.session_state["cc_archivos"] = archivos
    st.session_state.pop("cc_resultado", None)

if st.button("Procesar", type="primary", disabled=not (planificado and siol)):
    st.session_state.pop("cc_resultado", None)
    try:
        with st.spinner("Procesando..."):
            st.session_state["cc_resultado"] = generar_reporte(planificado, siol)
    except Exception as e:
        st.error(f"No se pudo procesar. Revisa el formato de los archivos.\n\nDetalle: {e}")

if "cc_resultado" in st.session_state:
    st.success("Reporte generado.")
    st.download_button(
        "Descargar Excel",
        st.session_state["cc_resultado"],
        file_name=f"{nombre.removesuffix('.xlsx')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
