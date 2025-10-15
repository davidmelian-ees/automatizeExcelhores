from flask import Flask, request, send_file, render_template, jsonify, flash, redirect, url_for
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import re
import os
import tempfile
from werkzeug.utils import secure_filename
import io

app = Flask(__name__)
app.secret_key = 'tu_clave_secreta_aqui'  # Cambia esto por una clave secreta real

# Configuración
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'csv'}

# Crear carpeta de uploads si no existe
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def create_excel_from_dataframe(df):
    """
    Función principal para crear Excel desde DataFrame
    """
    # Verificar que el DataFrame no esté vacío
    if df.empty:
        raise ValueError("El archivo CSV está vacío")
    
    # Filtrar la fila "Total" si existe
    if 'Proyecto' in df.columns:
        df = df[df['Proyecto'] != 'Total'].copy()
    
    # Verificar que aún tengamos datos después del filtro
    if df.empty:
        raise ValueError("No hay datos válidos para procesar después de filtrar")
    
    # Verificar columnas requeridas
    required_columns = ['Fecha de inicio', 'Nombre para Mostrar', 'Tiempo Empleado (h)', 
                       'Clave', 'Descripción del Trabajo']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    if missing_columns:
        raise ValueError(f'Faltan columnas requeridas en el CSV: {", ".join(missing_columns)}')
    
    # Convertir fechas para ordenamiento
    def parse_date(fecha_str):
        try:
            fecha_str = str(fecha_str)
            if pd.isna(fecha_str) or fecha_str == 'nan':
                return datetime.now()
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
    
    # Crear un nuevo workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Report setmanal variable'
    
    # Copiar los estilos de encabezado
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
    current_row = 4  # Empezar en fila 4 (después del encabezado)
    
    for index, row in df.iterrows():
        # Convertir fecha
        try:
            fecha_str = str(row['Fecha de inicio'])
            if pd.isna(fecha_str) or fecha_str == 'nan':
                fecha = datetime.now()
            elif 'T' in fecha_str:
                fecha = datetime.strptime(fecha_str.split('T')[0], '%Y-%m-%d')
            else:
                fecha = datetime.strptime(fecha_str.split(' ')[0], '%Y-%m-%d')
        except:
            fecha = datetime.now()
        
        # Convertir horas (cambiar coma por punto si es necesario)
        try:
            horas_str = str(row['Tiempo Empleado (h)']).replace(',', '.')
            if pd.isna(horas_str) or horas_str == 'nan':
                horas = 0.0
            else:
                horas = float(horas_str)
        except:
            horas = 0.0
        
        # Llenar las celdas con bordes
        data_cell = ws.cell(row=current_row, column=2, value=fecha)  # DATA
        data_cell.border = thin_border
        
        # Limpiar el nombre de persona quitando "externs Vanture" (sin importar mayúsculas/minúsculas)
        nombre_persona = str(row['Nombre para Mostrar']) if not pd.isna(row['Nombre para Mostrar']) else 'Sin nombre'
        # Usar expresión regular para eliminar "externs vanture" sin importar mayúsculas
        nombre_persona = re.sub(r'externs\s+vanture\s*', '', nombre_persona, flags=re.IGNORECASE).strip()
        # Limpiar espacios extra y comas que puedan quedar
        nombre_persona = ' '.join(nombre_persona.split())  # Elimina espacios múltiples
        if nombre_persona.startswith(','):
            nombre_persona = nombre_persona[1:].strip()
        if nombre_persona.endswith(','):
            nombre_persona = nombre_persona[:-1].strip()
        if not nombre_persona or nombre_persona == 'nan':
            nombre_persona = 'Sin nombre'
        
        persona_cell = ws.cell(row=current_row, column=3, value=nombre_persona)  # PERSONA
        persona_cell.border = thin_border
        
        horas_cell = ws.cell(row=current_row, column=4, value=horas)  # HORES
        horas_cell.border = thin_border
        
        # PETICIÓ con hipervínculo
        clave = str(row['Clave']) if not pd.isna(row['Clave']) else 'N/A'
        peticion_cell = ws.cell(row=current_row, column=5, value=clave)
        # Crear hipervínculo a Jira solo si la clave es válida
        if clave != 'N/A' and clave != 'nan':
            hyperlink_url = f"https://infraestructures.atlassian.net/browse/{clave}"
            peticion_cell.hyperlink = hyperlink_url
            peticion_cell.font = Font(color="0000FF", underline="single")  # Azul y subrayado
        peticion_cell.border = thin_border
        
        # TÍTOL / ACTIVITAT con ajuste automático de texto
        descripcion = str(row['Descripción del Trabajo']) if not pd.isna(row['Descripción del Trabajo']) else 'Sin descripción'
        if descripcion == 'nan':
            descripcion = 'Sin descripción'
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
    
    return wb

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/convert', methods=['POST'])
def convert_csv_to_excel():
    """
    API endpoint para convertir CSV a Excel
    """
    try:
        # Verificar si se subió un archivo
        if 'file' not in request.files:
            return jsonify({'error': 'No se encontró archivo'}), 400
        
        file = request.files['file']
        
        # Verificar si se seleccionó un archivo
        if file.filename == '':
            return jsonify({'error': 'No se seleccionó archivo'}), 400
        
        # Verificar extensión del archivo
        if not allowed_file(file.filename):
            return jsonify({'error': 'Tipo de archivo no permitido. Solo se permiten archivos CSV'}), 400
        
        # Leer el CSV
        df = pd.read_csv(file)
        
        # Verificar que el CSV tenga las columnas mínimas necesarias
        required_columns = ['Fecha de inicio', 'Nombre para Mostrar', 'Tiempo Empleado (h)', 
                          'Clave', 'Descripción del Trabajo']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            return jsonify({
                'error': f'Faltan columnas requeridas en el CSV: {", ".join(missing_columns)}'
            }), 400
        
        # Crear el Excel
        wb = create_excel_from_dataframe(df)
        
        # Guardar en memoria
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        # Generar nombre de archivo
        fecha_actual = datetime.now().strftime("%d%m%Y_%H%M%S")
        filename = f"Horas_{fecha_actual}_Jesús_David_Melián.xlsx"
        
        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        return jsonify({'error': f'Error procesando archivo: {str(e)}'}), 500

@app.route('/upload', methods=['POST'])
def upload_file():
    """
    Endpoint para subir archivo desde la interfaz web
    """
    try:
        # Verificar si se subió un archivo
        if 'file' not in request.files:
            flash('No se seleccionó archivo')
            return redirect(url_for('index'))
        
        file = request.files['file']
        
        if file.filename == '':
            flash('No se seleccionó archivo')
            return redirect(url_for('index'))
        
        if not allowed_file(file.filename):
            flash('Tipo de archivo no permitido. Solo se permiten archivos CSV')
            return redirect(url_for('index'))
        
        # Leer el CSV
        df = pd.read_csv(file)
        
        # Verificar columnas requeridas
        required_columns = ['Fecha de inicio', 'Nombre para Mostrar', 'Tiempo Empleado (h)', 
                          'Clave', 'Descripción del Trabajo']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            flash(f'Faltan columnas requeridas en el CSV: {", ".join(missing_columns)}')
            return redirect(url_for('index'))
        
        # Crear el Excel
        wb = create_excel_from_dataframe(df)
        
        # Guardar en memoria
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        # Generar nombre de archivo
        fecha_actual = datetime.now().strftime("%d%m%Y_%H%M%S")
        filename = f"Horas_{fecha_actual}_Jesús_David_Melián.xlsx"
        
        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        flash(f'Error procesando archivo: {str(e)}')
        return redirect(url_for('index'))

@app.route('/health')
def health_check():
    """
    Endpoint para verificar que la API está funcionando
    """
    return jsonify({
        'status': 'OK',
        'message': 'API de conversión CSV a Excel funcionando correctamente',
        'timestamp': datetime.now().isoformat()
    })

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)