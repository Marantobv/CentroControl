import hashlib
from io import BytesIO

import streamlit as st

from logica.diferencias import generar_diferencias
from logica.tareo import listar_hojas

st.title("🔍 Diferencias de tareo")
st.subheader("Módulo 2 · Precierre vs Cierre")
st.write("Compara el Precierre con el Cierre y descarga el reporte de diferencias.")

# ---------------- 1. Precierre
pre = st.file_uploader("1. Archivo de Precierre", type="xlsx", key="dif_pre")
hoja_pre = None
if pre:
    try:
        hojas = listar_hojas(pre)
    except ValueError as e:
        hojas = []
        st.error(str(e))
    if len(hojas) > 1:
        por_defecto = next((i for i, h in enumerate(hojas) if h.strip().lower() == "tareo"), 0)
        hoja_pre = st.radio(
            "Hoja del Precierre", hojas, index=por_defecto, horizontal=True, key=f"dif_hoja_{pre.file_id}"
        )
    elif hojas:
        hoja_pre = hojas[0]
        st.info(f"El Precierre solo tiene la hoja '{hoja_pre}'. Se usará esa.")

# ---------------- 2. Cierre (el generado en el módulo 1 o uno subido)
previo = st.session_state.get("tareo_resultado")  # (excel, resumen) del módulo 1
usar_modulo1 = False
if previo:
    origen = st.radio(
        "2. Archivo de Cierre",
        ["Usar el generado en el módulo 1", "Subir otro archivo"],
        key="dif_origen",
    )
    usar_modulo1 = origen == "Usar el generado en el módulo 1"
    if usar_modulo1:
        r1 = previo[1]
        st.caption(f"Cierre del módulo 1: {r1['mes']} {r1['anno']} · hoja {r1['hoja']}")

cierre, id_cierre = None, None
if usar_modulo1:
    cierre, id_cierre = BytesIO(previo[0]), hashlib.md5(previo[0]).hexdigest()
else:
    subido = st.file_uploader(
        "2. Archivo de Cierre (el Excel generado en el módulo 1)", type="xlsx", key="dif_cie"
    )
    if subido:
        cierre, id_cierre = subido, subido.file_id

# ---------------- Procesar
listo = bool(pre and hoja_pre and cierre)

# Si cambia algún archivo u opción, se descarta el resultado anterior
clave = (pre.file_id if pre else None, hoja_pre, id_cierre)
if st.session_state.get("dif_clave") != clave:
    st.session_state["dif_clave"] = clave
    st.session_state.pop("dif_resultado", None)

if st.button("Procesar", type="primary", disabled=not listo, key="dif_procesar"):
    st.session_state.pop("dif_resultado", None)
    try:
        with st.spinner("Procesando... puede tardar un poco."):
            st.session_state["dif_resultado"] = generar_diferencias(pre, hoja_pre, cierre)
    except ValueError as e:
        st.error(str(e))
    except Exception as e:
        st.error(f"No se pudo procesar. Revisa el formato de los archivos.\n\nDetalle: {e}")

if "dif_resultado" in st.session_state:
    excel, r = st.session_state["dif_resultado"]
    st.success(f"Reporte generado: {r['mes']}")
    c1, c2, c3 = st.columns(3)
    c1.metric("Personas comparadas", r["personas"])
    c2.metric("Con diferencias", r["con_diferencia"])
    c3.metric("Registros de detalle", r["registros"])
    for aviso in r["avisos"]:
        st.warning(aviso)
    st.download_button(
        "Descargar Excel",
        excel,
        file_name=r["archivo"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
