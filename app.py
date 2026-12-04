import streamlit as st

st.set_page_config(page_title="Reportes", page_icon="📊", layout="centered")


def proximamente():
    st.title("🚧 Próximamente")
    st.write("Aquí irá la siguiente opción.")


paginas = {
    "Opciones": [
        st.Page("vistas/centro_costos.py", title="Centro de Costos", icon="🏢", default=True),
    ],
    "Tareo": [
        st.Page("vistas/tareo.py", title="1. Consolidado de cierre", icon="🗓️"),
        st.Page("vistas/tareo_diferencias.py", title="2. Diferencias", icon="🔍"),
    ],
}

st.navigation(paginas).run()