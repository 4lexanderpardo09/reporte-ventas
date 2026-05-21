from model import ExcelProcessor
from view import StreamlitView
import streamlit as st

class ReportController:
    def __init__(self):
        self.model = ExcelProcessor()
        self.view = StreamlitView()

    def run(self):
        self.view.setup_page()
        
        inputs = self.view.render_uploaders()
        
        # Check if all required files are uploaded
        if inputs["file1"] and inputs["file2"] and inputs["file3"] and inputs["template"]:
            if inputs["sheet_name"]:
                if self.view.render_generate_button():
                    try:
                        # Prepare dictionary for model
                        files_dict = {
                            "file1": inputs["file1"],
                            "file2": inputs["file2"],
                            "file3": inputs["file3"]
                        }
                        
                        # Process
                        output_stream, filename, processed_data = self.model.process_files(
                            files_dict, 
                            inputs["template"], 
                            inputs["sheet_name"]
                        )
                        
                        self.view.show_success("¡Reporte generado con éxito!")
                        
                        # Diagnóstico: mostrar columnas FORMAPAGO encontradas por archivo
                        with st.expander("🔍 Diagnóstico — columnas FORMAPAGO encontradas por archivo"):
                            for i, key in enumerate(["file1", "file2", "file3"], 1):
                                cols = processed_data.get(key, {}).get('_debug_formapago_cols', [])
                                st.write(f"**Archivo {i}:** {cols}")
                        
                        self.view.show_download_button(output_stream, f"{filename}.xlsx")
                        
                    except Exception as e:
                        self.view.show_error(f"Ocurrió un error: {str(e)}")
            else:
                self.view.show_error("Por favor seleccione una hoja de la plantilla.")

