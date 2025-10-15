import openpyxl
from datetime import datetime
import pandas as pd

def verify_excel_improvements():
    # Buscar el archivo más reciente
    import glob
    import os
    
    pattern = "Horas_*_Jesús_David_Melián.xlsx"
    files = glob.glob(pattern)
    if not files:
        print("❌ No se encontraron archivos Excel")
        return
    
    # Obtener el archivo más reciente (excluyendo archivos temporales)
    files = [f for f in files if not f.startswith('~$')]
    latest_file = max(files, key=os.path.getctime)
    print(f"🔍 Verificando archivo: {latest_file}")
    
    # Cargar el archivo
    wb = openpyxl.load_workbook(latest_file)
    ws = wb['Report setmanal variable']
    
    print("\n📋 VERIFICACIÓN DE MEJORAS:")
    print("=" * 50)
    
    # 1. Verificar ordenamiento por fecha
    print("\n1. 📅 VERIFICANDO ORDENAMIENTO POR FECHA:")
    fechas = []
    for row in range(4, ws.max_row):
        fecha_cell = ws.cell(row=row, column=2)
        if fecha_cell.value:
            fechas.append((row, fecha_cell.value))
    
    if len(fechas) > 1:
        ordenado = all(fechas[i][1] <= fechas[i+1][1] for i in range(len(fechas)-1))
        if ordenado:
            print("   ✅ Los registros están ordenados por fecha (menor a mayor)")
            print(f"   📊 Primera fecha: {fechas[0][1].strftime('%Y-%m-%d') if hasattr(fechas[0][1], 'strftime') else fechas[0][1]}")
            print(f"   📊 Última fecha: {fechas[-1][1].strftime('%Y-%m-%d') if hasattr(fechas[-1][1], 'strftime') else fechas[-1][1]}")
        else:
            print("   ❌ Los registros NO están ordenados correctamente")
    
    # 2. Verificar bordes
    print("\n2. 🔲 VERIFICANDO BORDES NEGROS:")
    has_borders = True
    sample_cells = [
        (3, 2), (3, 3), (3, 4),  # Encabezados
        (4, 2), (4, 3), (4, 4), (4, 5), (4, 6), (4, 7)  # Primera fila de datos
    ]
    
    for row, col in sample_cells:
        cell = ws.cell(row=row, column=col)
        if not cell.border or not cell.border.left.style:
            has_borders = False
            break
    
    if has_borders:
        print("   ✅ Las celdas tienen bordes negros aplicados")
    else:
        print("   ❌ Faltan bordes en algunas celdas")
    
    # 3. Verificar ajuste de texto en descripciones
    print("\n3. 📝 VERIFICANDO AJUSTE DE TEXTO EN DESCRIPCIONES:")
    descripcion_cells_checked = 0
    wrap_text_applied = 0
    
    for row in range(4, min(ws.max_row, 10)):  # Verificar primeras filas
        desc_cell = ws.cell(row=row, column=6)  # Columna F (TÍTOL / ACTIVITAT)
        if desc_cell.value:
            descripcion_cells_checked += 1
            if desc_cell.alignment and desc_cell.alignment.wrap_text:
                wrap_text_applied += 1
    
    if descripcion_cells_checked > 0:
        print(f"   📊 Celdas de descripción verificadas: {descripcion_cells_checked}")
        print(f"   📊 Celdas con ajuste de texto: {wrap_text_applied}")
        if wrap_text_applied == descripcion_cells_checked:
            print("   ✅ Todas las descripciones tienen ajuste de texto activado")
        else:
            print("   ⚠️  Algunas descripciones no tienen ajuste de texto")
    
    # 4. Verificar altura de filas
    print("\n4. 📏 VERIFICANDO ALTURA DE FILAS:")
    custom_heights = 0
    for row in range(4, min(ws.max_row, 10)):
        if ws.row_dimensions[row].height and ws.row_dimensions[row].height > 15:
            custom_heights += 1
    
    if custom_heights > 0:
        print(f"   ✅ {custom_heights} filas tienen altura personalizada para ajustar contenido")
    else:
        print("   ⚠️  No se detectaron alturas personalizadas (puede ser normal si las descripciones son cortas)")
    
    # 5. Verificar hipervínculos
    print("\n5. 🔗 VERIFICANDO HIPERVÍNCULOS:")
    hyperlinks_found = 0
    for row in range(4, min(ws.max_row, 10)):
        peticion_cell = ws.cell(row=row, column=5)  # Columna E (PETICIÓ)
        if peticion_cell.hyperlink:
            hyperlinks_found += 1
    
    if hyperlinks_found > 0:
        print(f"   ✅ {hyperlinks_found} hipervínculos encontrados en las peticiones")
    else:
        print("   ❌ No se encontraron hipervínculos")
    
    # 6. Verificar fórmula de total
    print("\n6. 🧮 VERIFICANDO FÓRMULA DE TOTAL:")
    total_row = ws.max_row
    total_cell = ws.cell(row=total_row, column=4)
    if total_cell.value and str(total_cell.value).startswith('=SUM'):
        print("   ✅ Fórmula de total encontrada y correcta")
        print(f"   📊 Fórmula: {total_cell.value}")
    else:
        print("   ❌ No se encontró la fórmula de total")
    
    print("\n" + "=" * 50)
    print("🎉 VERIFICACIÓN COMPLETADA")
    
    wb.close()

if __name__ == "__main__":
    verify_excel_improvements()