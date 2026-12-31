import streamlit as st
import mod_pdf
import mod_excel_subitem
import mod_xml
import mod_ncm

st.set_page_config(page_title="Portal de Control Aduanero", layout="wide")
st.title("Portal Integral de Control y Extracción")

tab1, tab2, tab3, tab4 = st.tabs([
    "1. PDF Certificado -> Excel",
    "2. Control Excel vs Excel (Subitem)",
    "3. Control Excel vs XML",
    "4. Comparador Códigos y NCM"
])

with tab1:
    mod_pdf.mostrar()

with tab2:
    mod_excel_subitem.mostrar()

with tab3:
    mod_xml.mostrar()

with tab4:
    mod_ncm.mostrar()
