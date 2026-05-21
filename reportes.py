
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from copy import copy
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading

# =================================================================================
# ========== LÓGICA DE PROCESAMIENTO (MODIFICADA PARA ACEPTAR ARGUMENTOS) =========
# =================================================================================

def cargar_datos_excel(path, sheet_name):
    df = pd.read_excel(path, sheet_name=sheet_name)
    df = df[df["COD_REGION"].notna() & (df["COD_REGION"] != 999)]
    df = df[df["TIPO_DOCUM"] != 'NE11']
    df = df[df["FORMAPAGO"].notna() & (df["FORMAPAGO"] != 'NO APLICA')]
    df = df.sort_values(by="FECHA_FACT", ascending=False)
    df["FECHA_FACT"] = df["FECHA_FACT"].dt.strftime("%d-%m-%Y")
    fecha = df["FECHA_FACT"].iloc[0]
    return df, fecha

def crear_pivot(df):
    pivot = pd.pivot_table(df, index="COD_REGION", columns="FORMAPAGO", values="VTAS_ANT_I", aggfunc="sum", fill_value=0)
    pivot2 = pd.pivot_table(df, index="COD_REGION", columns="DNONOMBRE", values="VTAS_ANT_I", aggfunc="sum", fill_value=0)
    return pivot, pivot2

def filtrar_datos1(pivot, pivot2):
    return {
        'CONTADO': pivot[['CONTADO']],
        'ALIADOS': pivot[['ALIADOS']],
        'FINANSUENOS': pivot[['FINANSUENOS']],
        'VENTAS BRILLA': pivot2[['VENTAS BRILLA']],
        'VENTAS SISTECREDITO': pivot2[['VENTAS SISTECREDITO']],
        'VENTAS ADDI': pivot2[['VENTAS ADDI']],
    }

def filtrar_datos2(pivot3, pivot4):
    return {
        'CONTADO': pivot3[['CONTADO']],
        'ALIADOS': pivot3[['ALIADOS']],
        'FINANSUEÑOS': pivot3[['FINANSUEÑOS']],
        'VENTAS BRILLA': pivot4[['VENTAS BRILLA']],
        'VENTAS SISTECREDITO': pivot4[['VENTAS SISTECREDITO']],
        'VENTAS ADDI': pivot4[['VENTAS ADDI']],
    }

def filtrar_datos3(pivot5, pivot6):
    return {
        'CONTADO': pivot5[['CONTADO']],
        'ALIADOS': pivot5[['ALIADOS']],
        'FINANSUEÑOS': pivot5[['FINANSUEÑOS']],
        'VENTAS BRILLA': pivot6[['VENTAS BRILLA']],
        'VENTAS SISTECREDITO': pivot6[['VENTAS SISTECREDITO']],
    }

def cargar_o_crear_libro(path):
    try:
        wb = load_workbook(path)
    except FileNotFoundError:
        wb = Workbook()
        wb.remove(wb.active)
    return wb

def crear_hoja_si_no_existe(wb, nombre_hoja):
    if nombre_hoja in wb.sheetnames:
        return wb[nombre_hoja]
    else:
        return wb.create_sheet(title=nombre_hoja)

def copiar_hoja(ws_origen, ws_dest):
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
    for col in ws_origen.column_dimensions:
        ws_dest.column_dimensions[col].width = ws_origen.column_dimensions[col].width
        ws_dest.column_dimensions[col].hidden = ws_origen.column_dimensions[col].hidden
    for row_dim in ws_origen.row_dimensions:
        ws_dest.row_dimensions[row_dim].height = ws_origen.row_dimensions[row_dim].height
        ws_dest.row_dimensions[row_dim].hidden = ws_origen.row_dimensions[row_dim].hidden

def insertar_valores1(ws_dest, datos):
    for i, valor in enumerate(datos['CONTADO']['CONTADO'], start=4):
        ws_dest.cell(row=i, column=4, value=valor)
    for i, valor in enumerate(datos['ALIADOS']['ALIADOS'], start=4):
        ws_dest.cell(row=i, column=8, value=valor)
    for i, valor in enumerate(datos['FINANSUENOS']['FINANSUENOS'], start=4):
        ws_dest.cell(row=i, column=12, value=valor)
    for i, valor in enumerate(datos['VENTAS BRILLA']['VENTAS BRILLA'], start=4):
        ws_dest.cell(row=i, column=16, value=valor)
    for i, valor in enumerate(datos['VENTAS SISTECREDITO']['VENTAS SISTECREDITO'], start=4):
        ws_dest.cell(row=i, column=17, value=valor)
    for i, valor in enumerate(datos['VENTAS ADDI']['VENTAS ADDI'], start=4):
        ws_dest.cell(row=i, column=18, value=valor)

def insertar_valores2(ws_dest, datos):
    for i, valor in enumerate(datos['CONTADO']['CONTADO'], start=18):
        ws_dest.cell(row=i, column=4, value=valor)
    for i, valor in enumerate(datos['ALIADOS']['ALIADOS'], start=18):
        ws_dest.cell(row=i, column=8, value=valor)
    for i, valor in enumerate(datos['FINANSUENOS']['FINANSUENOS'], start=18):
        ws_dest.cell(row=i, column=12, value=valor)
    for i, valor in enumerate(datos['VENTAS BRILLA']['VENTAS BRILLA'], start=18):
        ws_dest.cell(row=i, column=16, value=valor)
    for i, valor in enumerate(datos['VENTAS SISTECREDITO']['VENTAS SISTECREDITO'], start=18):
        ws_dest.cell(row=i, column=17, value=valor)
    for i, valor in enumerate(datos['VENTAS ADDI']['VENTAS ADDI'], start=18):
        ws_dest.cell(row=i, column=18, value=valor)

def insertar_valores3(ws_dest, datos):
    for i, valor in enumerate(datos['CONTADO']['CONTADO'], start=32):
        ws_dest.cell(row=i, column=4, value=valor)
    for i, valor in enumerate(datos['ALIADOS']['ALIADOS'], start=32):
        ws_dest.cell(row=i, column=8, value=valor)
    for i, valor in enumerate(datos['FINANSUENOS']['FINANSUENOS'], start=32):
        ws_dest.cell(row=i, column=12, value=valor)
    for i, valor in enumerate(datos['VENTAS BRILLA']['VENTAS BRILLA'], start=32):
        ws_dest.cell(row=i, column=16, value=valor)
    for i, valor in enumerate(datos['VENTAS SISTECREDITO']['VENTAS SISTECREDITO'], start=32):
        ws_dest.cell(row=i, column=17, value=valor)

def procesar_archivos(archivo1, archivo2, archivo3, nuevo_archivo, hoja_origen):
    df1, fecha_actual = cargar_datos_excel(archivo1, 'Page 001')
    df2, _ = cargar_datos_excel(archivo2, 'Page 001')
    df3, _ = cargar_datos_excel(archivo3, 'Page 001')
    
    pivot, pivot2 = crear_pivot(df1)
    pivot3, pivot4 = crear_pivot(df2)
    pivot5, pivot6 = crear_pivot(df3)
    
    datos_filtrados = filtrar_datos1(pivot, pivot2)
    datos_filtrados2 = filtrar_datos2(pivot3, pivot4)
    datos_filtrados3 = filtrar_datos3(pivot5, pivot6)

    wb = cargar_o_crear_libro(nuevo_archivo)
    ws_dest = crear_hoja_si_no_existe(wb, fecha_actual)
    
    if hoja_origen not in wb.sheetnames:
        raise ValueError(f"La hoja plantilla '{hoja_origen}' no se encontró en el archivo de destino.")
        
    ws_origen = wb[hoja_origen]

    copiar_hoja(ws_origen, ws_dest)
    insertar_valores1(ws_dest, datos_filtrados)
    insertar_valores2(ws_dest, datos_filtrados2)
    insertar_valores3(ws_dest, datos_filtrados3)

    wb.save(nuevo_archivo)
    return f"Reporte '{fecha_actual}' creado en {nuevo_archivo}"

# =================================================================
# ========== INTERFAZ GRÁFICA DE USUARIO (GUI) CON TKINTER =========
# =================================================================

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Generador de Reportes de Ventas")
        self.root.geometry("600x450")

        self.file_paths = {
            "file1": tk.StringVar(),
            "file2": tk.StringVar(),
            "file3": tk.StringVar(),
            "report_file": tk.StringVar(),
        }
        self.template_sheet = tk.StringVar()

        # --- Widgets ---
        main_frame = ttk.Frame(root, padding="10")
        main_frame.pack(fill="both", expand=True)

        # Archivos de origen
        source_frame = ttk.LabelFrame(main_frame, text="1. Seleccione los 3 archivos de consulta", padding="10")
        source_frame.pack(fill="x", pady=5)
        
        self.create_file_selector(source_frame, "Archivo 1:", self.file_paths["file1"])
        self.create_file_selector(source_frame, "Archivo 2:", self.file_paths["file2"])
        self.create_file_selector(source_frame, "Archivo 3:", self.file_paths["file3"])

        # Archivo de reporte y plantilla
        report_frame = ttk.LabelFrame(main_frame, text="2. Seleccione el archivo de reporte y la hoja plantilla", padding="10")
        report_frame.pack(fill="x", pady=5)

        self.create_file_selector(report_frame, "Archivo de Reporte:", self.file_paths["report_file"], self.update_sheet_options)
        
        ttk.Label(report_frame, text="Hoja Plantilla:").grid(row=1, column=0, sticky="w", padx=5, pady=5)
        self.sheet_menu = ttk.OptionMenu(report_frame, self.template_sheet, "Seleccione un archivo de reporte primero")
        self.sheet_menu.grid(row=1, column=1, columnspan=2, sticky="ew", padx=5, pady=5)

        # Botón de ejecución y estado
        action_frame = ttk.Frame(main_frame, padding="10")
        action_frame.pack(fill="x", pady=10)

        self.run_button = ttk.Button(action_frame, text="Generar Reporte", command=self.run_processing)
        self.run_button.pack(pady=10)

        self.status_label = ttk.Label(action_frame, text="Listo para empezar.", relief="sunken", padding=5)
        self.status_label.pack(fill="x", expand=True)

    def create_file_selector(self, parent, label_text, string_var, command=None):
        row = parent.grid_size()[1]
        ttk.Label(parent, text=label_text).grid(row=row, column=0, sticky="w", padx=5, pady=5)
        entry = ttk.Entry(parent, textvariable=string_var, state="readonly")
        entry.grid(row=row, column=1, sticky="ew", padx=5, pady=5)
        button = ttk.Button(parent, text="Buscar...", command=lambda: self.browse_file(string_var, command))
        button.grid(row=row, column=2, padx=5, pady=5)
        parent.columnconfigure(1, weight=1)

    def browse_file(self, string_var, command=None):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if file_path:
            string_var.set(file_path)
            if command:
                command()

    def update_sheet_options(self):
        report_path = self.file_paths["report_file"].get()
        if not report_path:
            return
        
        try:
            self.status_label.config(text=f"Cargando hojas de '{report_path.split('/')[-1]}'...")
            wb = load_workbook(report_path, read_only=True)
            sheet_names = wb.sheetnames
            
            menu = self.sheet_menu["menu"]
            menu.delete(0, "end")
            
            if not sheet_names:
                self.template_sheet.set("No se encontraron hojas")
                return

            for name in sheet_names:
                menu.add_command(label=name, command=lambda value=name: self.template_sheet.set(value))
            
            self.template_sheet.set(sheet_names[0])
            self.status_label.config(text="Hojas cargadas. Seleccione la plantilla.")
        except Exception as e:
            messagebox.showerror("Error al leer archivo", f"No se pudo leer el archivo de reporte: {e}")
            self.status_label.config(text="Error al cargar hojas.")

    def run_processing(self):
        # Validar que todos los campos están llenos
        for key, var in self.file_paths.items():
            if not var.get():
                messagebox.showerror("Error", f"Por favor, seleccione el archivo para: {key}")
                return
        if not self.template_sheet.get() or "Seleccione" in self.template_sheet.get():
            messagebox.showerror("Error", "Por favor, seleccione una hoja plantilla.")
            return

        self.run_button.config(state="disabled")
        self.status_label.config(text="Procesando... Esto puede tardar unos segundos.")
        
        # Ejecutar en un hilo separado para no congelar la GUI
        thread = threading.Thread(target=self.processing_thread)
        thread.start()

    def processing_thread(self):
        try:
            result_message = procesar_archivos(
                self.file_paths["file1"].get(),
                self.file_paths["file2"].get(),
                self.file_paths["file3"].get(),
                self.file_paths["report_file"].get(),
                self.template_sheet.get()
            )
            self.root.after(0, self.on_processing_complete, result_message)
        except Exception as e:
            self.root.after(0, self.on_processing_error, e)

    def on_processing_complete(self, message):
        self.status_label.config(text="¡Completado!")
        messagebox.showinfo("Proceso Finalizado", message)
        self.run_button.config(state="normal")

    def on_processing_error(self, error):
        self.status_label.config(text="Error durante el procesamiento.")
        messagebox.showerror("Error", f"Ocurrió un error: {error}")
        self.run_button.config(state="normal")


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
