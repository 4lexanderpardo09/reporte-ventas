import pandas as pd
from openpyxl import Workbook
from model import ExcelProcessor
import io
import os

def create_dummy_input_file(filename, date_str):
    df = pd.DataFrame({
        "COD_REGION": [1, 2],
        "TIPO_DOCUM": ["FV", "FV"],
        "FORMAPAGO": ["CONTADO", "CREDITO"],
        "FECHA_FACT": [date_str, date_str],
        "VTAS_ANT_I": [1000, 2000],
        "DNONOMBRE": ["CLIENTE A", "CLIENTE B"]
    })
    # Save to bytes
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name="Page 001", index=False)
    output.seek(0)
    return output

def create_dummy_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Page 001"
    
    # Place anchors at random rows
    # Anchor 1 at row 5
    ws.cell(row=5, column=4, value="CONTADO") 
    # Anchor 2 at row 20
    ws.cell(row=20, column=4, value="CONTADO")
    # Anchor 3 at row 35
    ws.cell(row=35, column=4, value="CONTADO")
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

def test_processing():
    print("Starting test...")
    processor = ExcelProcessor()
    
    # Create inputs
    file1 = create_dummy_input_file("f1.xlsx", "01-01-2023")
    file2 = create_dummy_input_file("f2.xlsx", "01-12-2022")
    file3 = create_dummy_input_file("f3.xlsx", "01-11-2022")
    
    template = create_dummy_template()
    
    files_dict = {
        "file1": file1,
        "file2": file2,
        "file3": file3
    }
    
    print("Processing...")
    try:
        output_stream, filename = processor.process_files(files_dict, template, "Page 001")
        print(f"Success! Output filename: {filename}")
        
        # Verify content
        wb = pd.read_excel(output_stream, sheet_name=filename, engine='openpyxl', header=None)
        
        # Check if data was inserted relative to anchors
        # Anchor 1 at row 5 -> Data at row 6 (index 5)
        # Anchor 2 at row 20 -> Data at row 21 (index 20)
        # Anchor 3 at row 35 -> Data at row 36 (index 35)
        
        # Note: pandas header=None means row 1 is index 0.
        # Excel row 6 is index 5.
        
        # We expect values at:
        # Row 6, Col 4 (CONTADO) -> Should have 1000
        # Row 6, Col 12 (CREDITO) -> Should have 2000
        
        # Let's inspect specific cells
        # We need to re-read with openpyxl to be sure of coordinates
        output_stream.seek(0)
        from openpyxl import load_workbook
        wb_check = load_workbook(output_stream)
        ws_check = wb_check[filename]
        
        # Check Anchor 1 data
        val_contado = ws_check.cell(row=6, column=4).value
        val_credito = ws_check.cell(row=6, column=12).value
        
        print(f"Row 6 Col 4 (CONTADO): {val_contado}")
        print(f"Row 6 Col 12 (CREDITO): {val_credito}")
        
        if val_contado == 1000 and val_credito == 2000:
            print("Anchor 1 logic PASSED")
        else:
            print("Anchor 1 logic FAILED")
            
        # Check Anchor 2 data (Row 21)
        val_contado_2 = ws_check.cell(row=21, column=4).value
        print(f"Row 21 Col 4 (CONTADO): {val_contado_2}")
        
        if val_contado_2 == 1000:
             print("Anchor 2 logic PASSED")
        else:
             print("Anchor 2 logic FAILED")

    except Exception as e:
        print(f"Test FAILED with error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    test_processing()
