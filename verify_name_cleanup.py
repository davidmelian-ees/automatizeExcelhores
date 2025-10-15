import openpyxl
import glob
import os

def verify_name_cleanup():
    # Buscar el archivo más reciente
    pattern = "Horas_*_Jesús_David_Melián.xlsx"
    files = glob.glob(pattern)
    if not files:
        print("❌ No se encontraron archivos Excel")
        return
    
    # Obtener el archivo más reciente
    latest_file = max(files, key=os.path.getctime)
    print(f"🔍 Verificando limpieza de nombres en: {latest_file}")
    
    # Cargar el archivo
    wb = openpyxl.load_workbook(latest_file)
    ws = wb['Report setmanal variable']
    
    print("\n📋 VERIFICACIÓN DE LIMPIEZA DE NOMBRES:")
    print("=" * 50)
    
    nombres_encontrados = set()
    filas_con_externs = 0
    
    # Verificar todas las filas de datos
    for row in range(4, ws.max_row + 1):
        persona_cell = ws.cell(row=row, column=3)  # Columna C (PERSONA)
        if persona_cell.value:
            nombre = str(persona_cell.value)
            nombres_encontrados.add(nombre)
            
            # Verificar si todavía contiene "externs Vanture"
            if 'externs Vanture' in nombre.lower():
                filas_con_externs += 1
                print(f"   ⚠️  Fila {row}: '{nombre}' - Aún contiene 'externs Vanture'")
    
    print(f"\n📊 RESULTADOS:")
    print(f"   • Total de nombres únicos encontrados: {len(nombres_encontrados)}")
    print(f"   • Filas que aún contienen 'externs Vanture': {filas_con_externs}")
    
    if filas_con_externs == 0:
        print("   ✅ ¡Perfecto! Se eliminó 'externs Vanture' de todos los nombres")
    else:
        print("   ❌ Algunos nombres aún contienen 'externs Vanture'")
    
    print(f"\n📝 NOMBRES ÚNICOS ENCONTRADOS:")
    for nombre in sorted(nombres_encontrados):
        print(f"   • {nombre}")
    
    print("\n" + "=" * 50)
    print("🎉 VERIFICACIÓN DE LIMPIEZA COMPLETADA")
    
    wb.close()

if __name__ == "__main__":
    verify_name_cleanup()