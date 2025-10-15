import openpyxl
from openpyxl.utils import get_column_letter
import pandas as pd

# Leer el Excel final
wb = openpyxl.load_workbook('Horas_06102025_Jesús_David_Melián.xlsx')

print("=== ANÁLISIS DEL EXCEL ===\n")
print(f"Hojas disponibles: {wb.sheetnames}\n")

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    print(f"\n--- HOJA: {sheet_name} ---")
    print(f"Dimensiones: {ws.dimensions}")
    print(f"Rango usado: {ws.calculate_dimension()}")
    
    # Mostrar las primeras filas con datos
    print("\nPrimeras 20 filas con contenido:")
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=20, values_only=False), 1):
        row_values = []
        for cell in row:
            if cell.value is not None:
                # Mostrar valor y formato
                value = cell.value
                has_hyperlink = cell.hyperlink is not None
                has_fill = cell.fill.start_color.index != '00000000' if cell.fill else False
                has_font_color = cell.font.color is not None if cell.font else False
                
                info = f"{value}"
                if has_hyperlink:
                    info += f" [LINK: {cell.hyperlink.target}]"
                if has_fill:
                    info += f" [FILL]"
                if cell.font and cell.font.bold:
                    info += f" [BOLD]"
                    
                row_values.append(f"Col{cell.column}: {info}")
        
        if row_values:
            print(f"Fila {row_idx}: {' | '.join(row_values)}")
    
    # Información sobre formatos
    print("\n--- FORMATOS Y ESTILOS ---")
    for row_idx in range(1, min(21, ws.max_row + 1)):
        for col_idx in range(1, min(15, ws.max_column + 1)):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                if cell.hyperlink:
                    print(f"Celda {cell.coordinate}: Hipervínculo a {cell.hyperlink.target}")
                if cell.number_format and cell.number_format != 'General':
                    print(f"Celda {cell.coordinate}: Formato numérico = {cell.number_format}")

print("\n\n=== ANÁLISIS DEL CSV ===\n")
df = pd.read_csv('exportData (3).csv')
print(f"Columnas: {df.columns.tolist()}")
print(f"Número de filas: {len(df)}")
print("\nPrimeras filas:")
print(df.head())