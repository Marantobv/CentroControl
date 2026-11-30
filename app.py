import streamlit as st

st.set_page_config(page_title="Reportes", page_icon="📊", layout="centered")


def proximamente():
    st.title("🚧 Próximamente")
    st.write("Aquí irá la siguiente opción.")


paginas = [
    st.Page("vistas/centro_costos.py", title="Centro de Costos", icon="🏢", default=True),
    st.Page(proximamente, title="Próximamente", icon="🚧"),
]

st.navigation({"Opciones": paginas}).run()