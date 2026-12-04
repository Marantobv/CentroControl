import streamlit as st

from logica.tareo import generar_tareo, listar_hojas

st.title("🗓️ Tareo")
st.subheader("Módulo 1 · Consolidado de cierre")
st.write("Sube el archivo de cierre (primer o segundo cierre), elige la hoja y descarga el consolidado.")

archivo = st.file_uploader("Archivo de cierre", type="xlsx", key="tareo_archivo")

if archivo:
    try:
        hojas = listar_hojas(archivo)
    except ValueError as e:
        hojas = []
        st.error(str(e))

    if hojas:
        if len(hojas) > 1:
            # La clave incluye el archivo para que la selección se reinicie al subir otro
            hoja = st.radio(
                "Hoja con la que trabajar", hojas, horizontal=True, key=f"tareo_hoja_{archivo.file_id}"
            )
        else:
            hoja = hojas[0]
            st.info(f"El archivo solo tiene la hoja '{hoja}'. Se usará esa.")

        # Si cambia el archivo o la hoja, se descarta el resultado anterior
        clave = (archivo.file_id, hoja)
        if st.session_state.get("tareo_clave") != clave:
            st.session_state["tareo_clave"] = clave
            st.session_state.pop("tareo_resultado", None)

        if st.button("Procesar", type="primary", key="tareo_procesar"):
            st.session_state.pop("tareo_resultado", None)
            try:
                with st.spinner("Procesando..."):
                    st.session_state["tareo_resultado"] = generar_tareo(archivo, hoja)
            except ValueError as e:
                st.error(str(e))
            except Exception as e:
                st.error(f"No se pudo procesar. Revisa el formato del archivo.\n\nDetalle: {e}")

        if "tareo_resultado" in st.session_state:
            excel, r = st.session_state["tareo_resultado"]
            st.success(f"Reporte generado: {r['mes']} {r['anno']} ({r['dias']} días) · hoja {r['hoja']}")
            c1, c2 = st.columns(2)
            c1.metric("DNI únicos", r["dni_unicos"])
            c2.metric("DNI repetidos", r["dni_repetidos"])
            for aviso in r["avisos"]:
                st.warning(aviso)
            st.download_button(
                "Descargar Excel",
                excel,
                file_name=f"TAREO {r['mes'].upper()} {r['anno']} {r['hoja'].upper()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
