# 📊 Convertidor CSV a Excel - Horas de Trabajo

Una aplicación web Flask que convierte archivos CSV de horas de trabajo a formato Excel con formato profesional.

## ✨ Características

- 🔄 Conversión automática de CSV a Excel
- 📅 Ordenamiento por fecha (menor a mayor)
- 🔲 Bordes negros en todas las celdas
- 📝 Ajuste automático de texto en descripciones
- 🧹 Limpieza automática de nombres (elimina "Externs Vanture")
- 🔗 Hipervínculos automáticos a Jira
- 🎨 Formato profesional con colores y estilos
- 🌐 Interfaz web intuitiva
- 🔌 API REST para integración

## 🚀 Instalación

1. **Clonar o descargar el proyecto**
2. **Instalar dependencias:**
   ```bash
   pip install -r requirements.txt
   ```

## 📋 Requisitos del CSV

El archivo CSV debe contener las siguientes columnas:

- `Fecha de inicio` - Formato: YYYY-MM-DD o YYYY-MM-DD HH:MM:SS
- `Nombre para Mostrar` - Nombre de la persona
- `Tiempo Empleado (h)` - Horas trabajadas (puede usar coma o punto decimal)
- `Clave` - Código del ticket/proyecto (para hipervínculo a Jira)
- `Descripción del Trabajo` - Descripción de la actividad realizada

### Ejemplo de CSV válido:
```csv
Fecha de inicio,Nombre para Mostrar,Tiempo Empleado (h),Clave,Descripción del Trabajo
2025-10-01,Externs Vanture Jesus David Melian,8.5,PROJ-123,Desarrollo de funcionalidad
2025-10-02,Jesus David Melian,7.0,PROJ-124,Corrección de bugs
```

## 🖥️ Uso de la Interfaz Web

1. **Iniciar la aplicación:**
   ```bash
   python app.py
   ```

2. **Abrir en el navegador:**
   ```
   http://127.0.0.1:5000
   ```

3. **Subir archivo CSV:**
   - Arrastra y suelta tu archivo CSV
   - O haz clic en "Seleccionar Archivo CSV"
   - Haz clic en "Convertir a Excel"

4. **Descargar resultado:**
   - El archivo Excel se descargará automáticamente
   - Nombre del archivo: `Horas_DDMMYYYY_HHMMSS_Jesús_David_Melián.xlsx`

## 🔌 Uso de la API

### Endpoint de Conversión
```http
POST /api/convert
Content-Type: multipart/form-data

file: [archivo CSV]
```

### Ejemplo con curl:
```bash
curl -X POST -F "file=@mi_archivo.csv" http://127.0.0.1:5000/api/convert -o resultado.xlsx
```

### Endpoint de Salud
```http
GET /health
```

## 📁 Estructura del Proyecto

```
automatizeExcelhores/
├── app.py                      # Aplicación Flask principal
├── generate_excel_from_csv.py  # Script original (standalone)
├── templates/
│   └── index.html              # Interfaz web
├── uploads/                    # Carpeta temporal para archivos
├── requirements.txt            # Dependencias
├── test_app.py                # Pruebas locales
├── test_api.py                # Pruebas de API
└── README.md                  # Este archivo
```

## 🧪 Pruebas

### Probar función de conversión:
```bash
python test_app.py
```

### Probar API (requiere Flask ejecutándose):
```bash
python test_api.py
```

## 🎨 Formato del Excel Generado

El archivo Excel resultante incluye:

- **Encabezados con formato:** Fondo azul claro, texto en negrita, centrado
- **Bordes negros:** En todas las celdas
- **Columnas:**
  - `DATA` - Fecha en formato mm-dd-yy
  - `PERSONA` - Nombre limpio (sin "Externs Vanture")
  - `HORES` - Horas con 2 decimales
  - `PETICIÓ` - Clave con hipervínculo a Jira
  - `TÍTOL / ACTIVITAT` - Descripción con ajuste de texto
  - `IMPUTACIÓ HOLDED` - Valor fijo "ICAT OF202522"
- **Fila de total:** Suma automática de horas
- **Ajuste automático:** Altura de filas según contenido

## 🔧 Configuración

### Variables configurables en `app.py`:

- `UPLOAD_FOLDER`: Carpeta para archivos temporales
- `MAX_CONTENT_LENGTH`: Tamaño máximo de archivo (16MB por defecto)
- `secret_key`: Clave secreta de Flask (cambiar en producción)

### URL de Jira:
```python
hyperlink_url = f"https://infraestructures.atlassian.net/browse/{clave}"
```

## 🚨 Manejo de Errores

La aplicación maneja automáticamente:

- ✅ Archivos CSV vacíos o inválidos
- ✅ Columnas faltantes
- ✅ Datos nulos o vacíos
- ✅ Formatos de fecha incorrectos
- ✅ Valores de horas inválidos
- ✅ Archivos demasiado grandes

## 🌐 Despliegue

Para producción, usar un servidor WSGI como Gunicorn:

```bash
pip install gunicorn
gunicorn -w 4 -b 0.0.0.0:5000 app:app
```

## 📝 Notas

- Los archivos subidos se procesan en memoria y no se almacenan permanentemente
- La aplicación elimina automáticamente "Externs Vanture" de los nombres
- Los hipervínculos apuntan a la instancia de Jira de infraestructures.atlassian.net
- El formato de salida está optimizado para el flujo de trabajo específico

## 🤝 Contribuir

1. Fork el proyecto
2. Crear una rama para tu feature
3. Commit tus cambios
4. Push a la rama
5. Abrir un Pull Request

## 📄 Licencia

Este proyecto es de uso interno para automatización de reportes de horas.