import pandas as pd
from openpyxl import load_workbook, Workbook
from copy import copy
from datetime import datetime
import io

class ExcelProcessor:
    def __init__(self):
        pass

    def cargar_datos_excel(self, file_content, sheet_name="Page 001"):
        """
        Loads data from an Excel file (uploaded file object or path).
        """
        try:
            df = pd.read_excel(file_content, sheet_name=sheet_name)
            
            # Basic validation
            required_cols = ["COD_REGION", "TIPO_DOCUM", "FORMAPAGO", "FECHA_FACT", "VTAS_ANT_I", "DNONOMBRE"]
            missing = [col for col in required_cols if col not in df.columns]
            if missing:
                raise ValueError(f"Faltan columnas requeridas: {missing}")

            # Filtering logic from original script
            df = df[df["COD_REGION"].notna() & (df["COD_REGION"] != 999) & (df["COD_REGION"] != 401)]
            df = df[df["TIPO_DOCUM"] != 'NE11']
            df = df[df["FORMAPAGO"].notna() & (df["FORMAPAGO"] != 'NO APLICA')]
            
            # Date formatting
            df["FECHA_FACT"] = pd.to_datetime(df["FECHA_FACT"], errors='coerce')
            df.dropna(subset=["FECHA_FACT"], inplace=True)
            df = df.sort_values(by="FECHA_FACT", ascending=False)
            
            # Extract date for report title (using the first date found)
            if not df.empty:
                fecha_str = df["FECHA_FACT"].iloc[0].strftime("%d-%m-%Y")
            else:
                fecha_str = datetime.now().strftime("%d-%m-%Y")
                
            return df, fecha_str
        except Exception as e:
            raise ValueError(f"Error procesando archivo: {str(e)}")

    def crear_pivot(self, df):
        """Creates pivot tables for the logic."""
        pivot = pd.pivot_table(df, index="COD_REGION", columns="FORMAPAGO", values="VTAS_ANT_I", aggfunc="sum", fill_value=0)
        pivot2 = pd.pivot_table(df, index="COD_REGION", columns="DNONOMBRE", values="VTAS_ANT_I", aggfunc="sum", fill_value=0)
        return pivot, pivot2

    def filtrar_datos(self, pivot, pivot2):
        """Extracts specific columns needed for the report."""
        import unicodedata

        def normalize(s):
            """Quita tildes y pasa a mayúsculas para comparar."""
            return unicodedata.normalize('NFD', s).encode('ascii', 'ignore').decode('ascii').upper().strip()

        def safe_get(df, col):
            """Busca la columna exacta primero; si no, busca ignorando tildes."""
            if col in df.columns:
                return df[[col]]
            # Búsqueda flexible por nombre normalizado
            col_norm = normalize(col)
            for existing_col in df.columns:
                if normalize(str(existing_col)) == col_norm:
                    # Encontrada con grafía diferente — renombrar para consistencia
                    return df[[existing_col]].rename(columns={existing_col: col})
            # No encontrada: retorna ceros pero incluye aviso en el nombre
            return pd.DataFrame(index=df.index, columns=[col]).fillna(0)

        # Diagnóstico: columnas disponibles en FORMAPAGO
        formapago_cols = list(pivot.columns)

        return {
            'CONTADO': safe_get(pivot, 'CONTADO'),
            'ALIADOS': safe_get(pivot, 'ALIADOS'),
            'FINANSUENOS': safe_get(pivot, 'FINANSUENOS'),
            'VENTAS BRILLA': safe_get(pivot2, 'VENTAS BRILLA'),
            'VENTAS SISTECREDITO': safe_get(pivot2, 'VENTAS SISTECREDITO'),
            'VENTAS ADDI': safe_get(pivot2, 'VENTAS ADDI'),
            'VENTAS ALCANOS': safe_get(pivot2, 'VENTAS ALCANOS'),
            '_debug_formapago_cols': formapago_cols,  # Para diagnóstico
        }

    def cargar_o_crear_libro(self, file_content=None):
        if file_content:
            return load_workbook(file_content)
        return Workbook()

    def find_anchors(self, ws, keyword="CONTADO"):
        """
        Scans the worksheet for the keyword to determine start rows for insertion.
        Returns a list of (row, col) tuples.
        """
        anchors = []
        for row in ws.iter_rows():
            for cell in row:
                if cell.value == keyword:
                    anchors.append((cell.row, cell.column))
        return anchors

    def copiar_hoja(self, ws_origen, ws_dest):
        """Copies content and styles from one sheet to another."""
        for row in ws_origen.iter_rows():
            for cell in row:
                new_cell = ws_dest.cell(row=cell.row, column=cell.col_idx, value=cell.value)
                if cell.has_style:
                    new_cell.font = copy(cell.font)
                    new_cell.border = copy(cell.border)
                    new_cell.fill = copy(cell.fill)
                    new_cell.number_format = copy(cell.number_format)
                    new_cell.protection = copy(cell.protection)
                    new_cell.alignment = copy(cell.alignment)
        
        # Copy dimensions
        for col_name, dim in ws_origen.column_dimensions.items():
            ws_dest.column_dimensions[col_name].width = dim.width
            ws_dest.column_dimensions[col_name].hidden = dim.hidden
        for row_idx, dim in ws_origen.row_dimensions.items():
            ws_dest.row_dimensions[row_idx].height = dim.height
            ws_dest.row_dimensions[row_idx].hidden = dim.hidden

    def clean_sheet_name(self, name):
        """Excel has a 31 char limit and invalid chars for sheet names."""
        invalid_chars = ['\\', '/', '*', '?', ':', '[', ']']
        clean_name = name
        for char in invalid_chars:
            clean_name = clean_name.replace(char, '')
        return clean_name[:31]

    def insertar_valores(self, ws, datos, start_row, start_col_offset=0):
        """
        Inserts data starting from a specific row.
        Assumes standard column offsets from the 'CONTADO' header based on the template structure.
        The 'CONTADO' header is at column 4 (D) effectively in the original logic?
        
        Original logic:
        CONTADO -> col 4
        CREDICONTADO -> col 8
        CREDITO -> col 12
        BRILLA -> col 16
        SISTECREDITO -> col 17
        ADDI -> col 18 (Calculated based on sequence in original: 16, 17, 18)
        
        If we find 'CONTADO' at (row, col), then:
        CONTADO data goes to col
        CREDICONTADO data goes to col + 4
        CREDITO data goes to col + 8
        etc.
        
        Using the anchor column as the reference for 'CONTADO'.
        """
        
        # Mapping relative to the found "CONTADO" column
        # Original: CONTADO is at col 4.
        # CREDICONTADO at 8 (+4)
        # CREDITO at 12 (+8)
        # BRILLA at 16 (+12)
        # SISTECREDITO at 17 (+13)
        # ADDI at 18 (+14)
        
        base_col = start_col_offset # This should be the column where "CONTADO" was found
        
        mapping = {
            'CONTADO': 0,
            'ALIADOS': 4,
            'FINANSUENOS': 8,
            'VENTAS BRILLA': 12,
            'VENTAS SISTECREDITO': 13,
            'VENTAS ADDI': 14,
            'VENTAS ALCANOS': 15
        }

        # Data starts 1 row AFTER the header? Original script:
        # loop start=4 (header probably at 3) -> +1
        # loop start=18 (header probably at 17) -> +1
        # loop start=32 (header probably at 31) -> +1
        
        data_start_row = start_row + 1

        for key, offset in mapping.items():
            if key in datos:
                column_index = base_col + offset
                # Iterate through values
                # Note: datos[key] is a DataFrame. We extract 'value' column.
                # If dataframe has multiple columns, we need to be careful.
                # Previous logic: enumerate(datos['CONTADO']['CONTADO'])
                
                # Check if data exists for this key
                if key in datos and not datos[key].empty:
                     # Flatten values to list
                    values = datos[key].values.flatten()
                    
                    for i, valor in enumerate(values):
                        ws.cell(row=data_start_row + i, column=column_index, value=valor)

    def process_files(self, files_dict, template_file, template_sheet_name):
        """
        Main processing method.
        files_dict: { 'file1': content, 'file2': content, 'file3': content }
        Returns: BytesIO object of the processed Excel
        """
        
        # 1. Load Data
        dfs = {}
        fechas = {}
        for key, file_obj in files_dict.items():
            df, fecha = self.cargar_datos_excel(file_obj)
            dfs[key] = df
            fechas[key] = fecha

        # 2. Process Data (Pivot & Filter)
        processed_data = {}
        for key, df in dfs.items():
            pivot, pivot2 = self.crear_pivot(df)
            processed_data[key] = self.filtrar_datos(pivot, pivot2)

        # 3. Prepare Template
        wb = self.cargar_o_crear_libro(template_file)
        
        if template_sheet_name not in wb.sheetnames:
            raise ValueError(f"Hoja '{template_sheet_name}' no encontrada en la plantilla.")
            
        ws_template = wb[template_sheet_name]
        
        # Create new sheet for this report
        # Name it after the first file's date (or "Reporte Combined")
        # Original logic used first file's date
        new_sheet_name = self.clean_sheet_name(fechas.get('file1', 'Reporte'))
        
        # If sheet exists, maybe append a suffix or overwrite?
        # Let's simple create a unique one if needed or overwrite
        if new_sheet_name in wb.sheetnames:
             # If it exists, we might want to delete it to replace it, or rename
            del wb[new_sheet_name]
            
        ws_dest = wb.create_sheet(new_sheet_name)
        self.copiar_hoja(ws_template, ws_dest)

        # 4. Dynamic Insertion
        # Find anchors in the DESTINATION sheet (which is a copy of template)
        anchors = self.find_anchors(ws_dest, "CONTADO")
        
        # We expect 3 anchors for 3 files.
        # Sort anchors by row to ensure order matches file1, file2, file3
        anchors.sort(key=lambda x: x[0])
        
        keys = ['file1', 'file2', 'file3']
        
        if len(anchors) < 3:
            # Fallback or Warning? 
            # If fewer anchors than files, we might overwrite or skip.
            # Let's try to fill what we find.
            pass
            
        for i, key in enumerate(keys):
            if i < len(anchors):
                row, col = anchors[i]
                # Insert data
                self.insertar_valores(ws_dest, processed_data[key], row, col)

        # 5. Save to stream
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        return output, new_sheet_name, processed_data
