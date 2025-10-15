import openpyxl
from datetime import datetime

# Verificar el nuevo Excel generado
fecha_actual = datetime.now().strftime("%d%m%Y")
nombre_archivo = f"Horas_{fecha_actual}_Jesús_David_Melián.xlsx"

print(f"=== VERIFICACIÓN DEL NUEVO EXCEL: {nombre_archivo} ===\n")

try:
    wb = openpyxl.load_workbook(nombre_archivo)
    ws = wb.active
    
    print(f"Hoja: {ws.title}")
    print(f"Dimensiones: {ws.calculate_dimension()}")
    
    print("\n--- ENCABEZADOS ---")
    for col in range(2, 8):  # Columnas B a G
        cell = ws.cell(row=3, column=col)
        print(f"Columna {chr(64+col)}: {cell.value}")
    
    print("\n--- PRIMERAS 5 FILAS DE DATOS ---")
    for row in range(4, 9):  # Primeras 5 filas de datos
        row_data = []
        for col in range(2, 8):
            cell = ws.cell(row=row, column=col)
            value = cell.value
            if cell.hyperlink:
                value = f"{value} [LINK: {cell.hyperlink.target}]"
            row_data.append(f"Col{chr(64+col)}: {value}")
        print(f"Fila {row}: {' | '.join(row_data)}")
    
    # Verificar total
    print("\n--- FILA DE TOTAL ---")
    total_row = ws.max_row
    total_cell = ws.cell(row=total_row, column=4)
    print(f"Fórmula de total: {total_cell.value}")
    
    # Contar registros
    data_rows = ws.max_row - 4  # Restar encabezado y fila vacía inicial
    print(f"\n--- RESUMEN ---")
    print(f"Total de registros de datos: {data_rows}")
    print(f"Rango de datos: D4:D{total_row-1}")
    
except Exception as e:
    print(f"Error al verificar el archivo: {e}")