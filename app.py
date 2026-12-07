import streamlit as st

st.set_page_config(page_title="Reportes", page_icon="📊", layout="centered")



paginas = {
    "Opciones": [
        st.Page("vistas/centro_costos.py", title="Centro de Costos", icon="🏢", default=True),
        st.Page("vistas/novedades.py", title="Novedades", icon="📌"),
    ],
    "Tareo": [
        st.Page("vistas/tareo.py", title="1. Consolidado de cierre", icon="🗓️"),
        st.Page("vistas/tareo_diferencias.py", title="2. Diferencias", icon="🔍"),
    ],
}

st.navigation(paginas).run()