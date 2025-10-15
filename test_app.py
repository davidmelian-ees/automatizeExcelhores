import pandas as pd
import os
from datetime import datetime

def test_csv_creation():
    """Crear un CSV de prueba para testear la aplicación"""
    
    # Datos de prueba
    data = {
        'Fecha de inicio': [
            '2025-10-01',
            '2025-10-02',
            '2025-10-03',
            '2025-10-04'
        ],
        'Nombre para Mostrar': [
            'Externs Vanture Jesus David Melian Hernandez',
            'Jesus David Melian Hernandez',
            'Externs Vanture Jesus David Melian',
            'Jesus David Melian'
        ],
        'Tiempo Empleado (h)': [
            '8,5',
            '7.0',
            '6,25',
            '8.75'
        ],
        'Clave': [
            'PROJ-123',
            'PROJ-124',
            'PROJ-125',
            'PROJ-126'
        ],
        'Descripción del Trabajo': [
            'Desarrollo de funcionalidad para el módulo de usuarios con validaciones y pruebas unitarias',
            'Corrección de bugs en el sistema de autenticación',
            'Implementación de API REST para gestión de datos',
            'Documentación técnica y pruebas de integración'
        ],
        'Proyecto': [
            'Proyecto A',
            'Proyecto B',
            'Proyecto A',
            'Proyecto C'
        ]
    }
    
    # Crear DataFrame
    df = pd.DataFrame(data)
    
    # Guardar CSV de prueba
    test_csv_path = 'test_data.csv'
    df.to_csv(test_csv_path, index=False)
    
    print(f"✅ CSV de prueba creado: {test_csv_path}")
    print(f"📊 Datos de prueba:")
    print(df.to_string(index=False))
    
    return test_csv_path

def test_flask_app_locally():
    """Probar la función de conversión directamente"""
    from app import create_excel_from_dataframe
    
    # Crear CSV de prueba
    test_csv_path = test_csv_creation()
    
    try:
        # Leer CSV
        df = pd.read_csv(test_csv_path)
        print(f"\n📖 Leyendo CSV: {test_csv_path}")
        
        # Crear Excel
        print("🔄 Convirtiendo a Excel...")
        wb = create_excel_from_dataframe(df)
        
        # Guardar Excel de prueba
        fecha_actual = datetime.now().strftime("%d%m%Y_%H%M%S")
        excel_filename = f"test_output_{fecha_actual}.xlsx"
        wb.save(excel_filename)
        
        print(f"✅ Excel creado exitosamente: {excel_filename}")
        
        # Verificar que el archivo existe
        if os.path.exists(excel_filename):
            file_size = os.path.getsize(excel_filename)
            print(f"📁 Tamaño del archivo: {file_size} bytes")
            print(f"🎉 ¡Prueba exitosa!")
        else:
            print("❌ Error: El archivo Excel no se creó")
            
    except Exception as e:
        print(f"❌ Error durante la conversión: {str(e)}")
        import traceback
        traceback.print_exc()
    
    finally:
        # Limpiar archivo de prueba
        if os.path.exists(test_csv_path):
            os.remove(test_csv_path)
            print(f"🧹 Archivo de prueba eliminado: {test_csv_path}")

if __name__ == "__main__":
    print("🧪 INICIANDO PRUEBAS DE LA APLICACIÓN")
    print("=" * 50)
    test_flask_app_locally()
    print("=" * 50)
    print("🏁 PRUEBAS COMPLETADAS")