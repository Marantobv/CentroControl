import streamlit as st

from logica.novedades import ORDEN_HOJAS, generar_novedades

st.title("📌 Novedades")
st.write(
    "Sube el archivo de Precierre (se usa la hoja **Tareo**) y descarga el reporte de faltas "
    "y licencias: PCG, VAC, SUS, F y PSG."
)

archivo = st.file_uploader("Archivo de Precierre", type="xlsx", key="nov_archivo")

# Si cambia el archivo, se descarta el resultado anterior
clave = archivo.file_id if archivo else None
if st.session_state.get("nov_clave") != clave:
    st.session_state["nov_clave"] = clave
    st.session_state.pop("nov_resultado", None)

if st.button("Procesar", type="primary", disabled=not archivo, key="nov_procesar"):
    st.session_state.pop("nov_resultado", None)
    try:
        with st.spinner("Procesando..."):
            st.session_state["nov_resultado"] = generar_novedades(archivo)
    except ValueError as e:
        st.error(str(e))
    except Exception as e:
        st.error(f"No se pudo procesar. Revisa el formato del archivo.\n\nDetalle: {e}")

if "nov_resultado" in st.session_state:
    excel, r = st.session_state["nov_resultado"]
    st.success(f"Reporte generado: {r['mes']}")
    for columna, hoja in zip(st.columns(len(ORDEN_HOJAS)), ORDEN_HOJAS):
        columna.metric(hoja, r["conteos"][hoja])
    st.caption("Cantidad de rangos encontrados en cada hoja.")
    for aviso in r["avisos"]:
        st.warning(aviso)
    st.download_button(
        "Descargar Excel",
        excel,
        file_name=r["archivo"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
