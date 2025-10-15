import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import re

def create_excel_from_csv():
    # Leer el CSV
    print("Leyendo datos del CSV...")
    df = pd.read_csv('exportData (3).csv')
    
    # Filtrar la fila "Total" si existe
    df = df[df['Proyecto'] != 'Total'].copy()
    
    # Convertir fechas para ordenamiento
    def parse_date(fecha_str):
        try:
            fecha_str = str(fecha_str)
            if 'T' in fecha_str:
                return datetime.strptime(fecha_str.split('T')[0], '%Y-%m-%d')
            else:
                return datetime.strptime(fecha_str.split(' ')[0], '%Y-%m-%d')
        except:
            return datetime.now()
    
    # Agregar columna temporal para ordenamiento
    df['fecha_temp'] = df['Fecha de inicio'].apply(parse_date)
    
    # Ordenar por fecha de menor a mayor
    df = df.sort_values('fecha_temp').reset_index(drop=True)
    
    # Eliminar columna temporal
    df = df.drop('fecha_temp', axis=1)
    
    # Cargar la plantilla Excel existente para copiar el formato
    print("Cargando plantilla Excel...")
    template_wb = openpyxl.load_workbook('Horas_06102025_Jesús_David_Melián.xlsx')
    template_ws = template_wb['Report setmanal variable']
    
    # Crear un nuevo workbook
    print("Creando nuevo Excel...")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Report setmanal variable'
    
    # Copiar los estilos de encabezado de la plantilla
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(bold=True)
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Definir bordes negros
    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    # Crear encabezados (fila 3 como en la plantilla)
    headers = ['DATA', 'PERSONA', 'HORES', 'PETICIÓ', 'TÍTOL / ACTIVITAT', 'IMPUTACIÓ HOLDED']
    for col_idx, header in enumerate(headers, start=2):  # Empezar en columna B
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # Procesar los datos del CSV
    print("Procesando datos...")
    current_row = 4  # Empezar en fila 4 (después del encabezado)
    
    for index, row in df.iterrows():
        # Convertir fecha
        try:
            fecha_str = str(row['Fecha de inicio'])
            if 'T' in fecha_str:
                fecha = datetime.strptime(fecha_str.split('T')[0], '%Y-%m-%d')
            else:
                fecha = datetime.strptime(fecha_str.split(' ')[0], '%Y-%m-%d')
        except:
            fecha = datetime.now()
        
        # Convertir horas (cambiar coma por punto si es necesario)
        try:
            horas_str = str(row['Tiempo Empleado (h)']).replace(',', '.')
            horas = float(horas_str)
        except:
            horas = 0.0
        
        # Llenar las celdas con bordes
        data_cell = ws.cell(row=current_row, column=2, value=fecha)  # DATA
        data_cell.border = thin_border
        
        # Limpiar el nombre de persona quitando "externs Vanture" (sin importar mayúsculas/minúsculas)
        nombre_persona = str(row['Nombre para Mostrar'])
        # Usar expresión regular para eliminar "externs vanture" sin importar mayúsculas
        import re
        nombre_persona = re.sub(r'externs\s+vanture\s*', '', nombre_persona, flags=re.IGNORECASE).strip()
        # Limpiar espacios extra y comas que puedan quedar
        nombre_persona = ' '.join(nombre_persona.split())  # Elimina espacios múltiples
        if nombre_persona.startswith(','):
            nombre_persona = nombre_persona[1:].strip()
        if nombre_persona.endswith(','):
            nombre_persona = nombre_persona[:-1].strip()
        
        persona_cell = ws.cell(row=current_row, column=3, value=nombre_persona)  # PERSONA
        persona_cell.border = thin_border
        
        horas_cell = ws.cell(row=current_row, column=4, value=horas)  # HORES
        horas_cell.border = thin_border
        
        # PETICIÓ con hipervínculo
        clave = row['Clave']
        peticion_cell = ws.cell(row=current_row, column=5, value=clave)
        # Crear hipervínculo a Jira
        hyperlink_url = f"https://infraestructures.atlassian.net/browse/{clave}"
        peticion_cell.hyperlink = hyperlink_url
        peticion_cell.font = Font(color="0000FF", underline="single")  # Azul y subrayado
        peticion_cell.border = thin_border
        
        # TÍTOL / ACTIVITAT con ajuste automático de texto
        descripcion = row['Descripción del Trabajo']
        descripcion_cell = ws.cell(row=current_row, column=6, value=descripcion)
        descripcion_cell.alignment = Alignment(wrap_text=True, vertical="top")
        descripcion_cell.border = thin_border
        
        # IMPUTACIÓ HOLDED (valor fijo como en la plantilla)
        imputacion_cell = ws.cell(row=current_row, column=7, value="ICAT OF202522")
        imputacion_cell.border = thin_border
        
        current_row += 1
    
    # Agregar fila de total con bordes
    total_row = current_row
    total_cell = ws.cell(row=total_row, column=4, value=f"=SUM(D4:D{current_row-1})")
    total_cell.border = thin_border
    total_cell.font = Font(bold=True)
    
    # Aplicar formatos
    print("Aplicando formatos...")
    
    # Formato de fecha para columna B
    for row in range(4, current_row):
        ws.cell(row=row, column=2).number_format = 'mm-dd-yy'
    
    # Formato de número para columna D (horas)
    for row in range(4, current_row + 1):  # Incluir la fila de total
        ws.cell(row=row, column=4).number_format = '0.00'
    
    # Ajustar ancho de columnas
    column_widths = {
        'B': 12,  # DATA
        'C': 25,  # PERSONA
        'D': 8,   # HORES
        'E': 15,  # PETICIÓ
        'F': 50,  # TÍTOL / ACTIVITAT
        'G': 15   # IMPUTACIÓ HOLDED
    }
    
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width
    
    # Ajustar altura de filas automáticamente basándose en el contenido
    print("Ajustando altura de filas...")
    for row_num in range(4, current_row):
        # Obtener el contenido de la descripción
        descripcion_cell = ws.cell(row=row_num, column=6)
        if descripcion_cell.value:
            # Calcular líneas aproximadas basándose en la longitud del texto y el ancho de la columna
            texto = str(descripcion_cell.value)
            chars_per_line = 60  # Aproximadamente 60 caracteres por línea en la columna F
            lines_needed = max(1, len(texto) // chars_per_line + (1 if len(texto) % chars_per_line > 0 else 0))
            # Ajustar altura (15 puntos por línea aproximadamente)
            ws.row_dimensions[row_num].height = max(15, lines_needed * 15)
    
    # Generar nombre de archivo con fecha y hora actual para evitar conflictos
    fecha_actual = datetime.now().strftime("%d%m%Y_%H%M%S")
    nombre_archivo = f"Horas_{fecha_actual}_Jesús_David_Melián.xlsx"
    
    # Guardar el archivo
    print(f"Guardando archivo: {nombre_archivo}")
    wb.save(nombre_archivo)
    
    print(f"✅ Excel generado exitosamente: {nombre_archivo}")
    print(f"📊 Se procesaron {len(df)} registros")
    print(f"⏰ Total de horas: {df['Tiempo Empleado (h)'].str.replace(',', '.').astype(float).sum():.2f}")

if __name__ == "__main__":
    create_excel_from_csv()