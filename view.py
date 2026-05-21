import streamlit as st
import pandas as pd
from openpyxl import load_workbook

class StreamlitView:
    def __init__(self):
        pass

    def setup_page(self):
        st.set_page_config(page_title="Generador de Reportes", layout="wide")
        st.title("Generador de Reportes de Ventas")
        st.markdown("---")

    def render_uploaders(self):
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("1. Archivos de Consulta")
            file1 = st.file_uploader("Archivo 1 (Mes Actual)", type=["xlsx", "xls"], key="file1")
            file2 = st.file_uploader("Archivo 2 (Mes Anterior)", type=["xlsx", "xls"], key="file2")
            file3 = st.file_uploader("Archivo 3 (Dos Meses Antes)", type=["xlsx", "xls"], key="file3")

        with col2:
            st.subheader("2. Plantilla")
            template = st.file_uploader("Archivo Plantilla", type=["xlsx", "xls"], key="template")
            
            sheet_name = None
            if template:
                try:
                    wb = load_workbook(template, read_only=True)
                    sheet_names = wb.sheetnames
                    sheet_name = st.selectbox("Seleccione la Hoja Plantilla", sheet_names)
                except Exception as e:
                    st.error(f"Error leyendo plantilla: {e}")

        return {
            "file1": file1,
            "file2": file2,
            "file3": file3,
            "template": template,
            "sheet_name": sheet_name
        }

    def render_generate_button(self):
        return st.button("Generar Reporte", type="primary")

    def show_success(self, message):
        st.success(message)

    def show_error(self, message):
        st.error(message)

    def show_download_button(self, data, file_name):
        st.download_button(
            label="Descargar Reporte",
            data=data,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
