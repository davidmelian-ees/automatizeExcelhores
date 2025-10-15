import pandas as pd
import requests
import os
from datetime import datetime

def create_test_csv():
    """Crear un CSV de prueba"""
    data = {
        'Fecha de inicio': ['2025-10-01', '2025-10-02'],
        'Nombre para Mostrar': ['Externs Vanture Jesus David Melian', 'Jesus David Melian'],
        'Tiempo Empleado (h)': ['8,5', '7.0'],
        'Clave': ['PROJ-123', 'PROJ-124'],
        'Descripción del Trabajo': ['Desarrollo de funcionalidad', 'Corrección de bugs']
    }
    
    df = pd.DataFrame(data)
    df.to_csv('api_test.csv', index=False)
    return 'api_test.csv'

def test_api():
    """Probar la API"""
    try:
        # Crear CSV de prueba
        csv_file = create_test_csv()
        print(f"✅ CSV de prueba creado: {csv_file}")
        
        # Probar endpoint de salud
        print("🔍 Probando endpoint de salud...")
        health_response = requests.get('http://127.0.0.1:5000/health')
        print(f"Status: {health_response.status_code}")
        print(f"Response: {health_response.json()}")
        
        # Probar conversión
        print("\n🔄 Probando conversión CSV a Excel...")
        with open(csv_file, 'rb') as f:
            files = {'file': f}
            response = requests.post('http://127.0.0.1:5000/api/convert', files=files)
        
        if response.status_code == 200:
            # Guardar el archivo Excel
            excel_filename = f"api_test_output_{datetime.now().strftime('%H%M%S')}.xlsx"
            with open(excel_filename, 'wb') as f:
                f.write(response.content)
            print(f"✅ Excel generado exitosamente: {excel_filename}")
            print(f"📁 Tamaño: {len(response.content)} bytes")
        else:
            print(f"❌ Error en la API: {response.status_code}")
            print(f"Response: {response.text}")
            
    except requests.exceptions.ConnectionError:
        print("❌ No se pudo conectar a la API. ¿Está ejecutándose Flask?")
    except Exception as e:
        print(f"❌ Error: {str(e)}")
    finally:
        # Limpiar
        if os.path.exists('api_test.csv'):
            os.remove('api_test.csv')

if __name__ == "__main__":
    print("🧪 PROBANDO API DE FLASK")
    print("=" * 40)
    test_api()
    print("=" * 40)
    print("🏁 PRUEBA COMPLETADA")