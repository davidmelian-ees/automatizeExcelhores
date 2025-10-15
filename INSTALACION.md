# 🚀 Guía de Instalación - Convertidor CSV a Excel

Esta guía te ayudará a instalar y configurar el servidor web para el convertidor CSV a Excel.

## 📋 Requisitos Previos

### Sistema Operativo
- ✅ Windows 10/11
- ✅ macOS 10.14+
- ✅ Linux (Ubuntu 18.04+, CentOS 7+)

### Software Necesario
- **Python 3.7 o superior** (recomendado Python 3.9+)
- **pip** (gestor de paquetes de Python)

## 🔧 Instalación Paso a Paso

### 1. Verificar Python

Abre una terminal/PowerShell y verifica que Python esté instalado:

```bash
python --version
# o en algunos sistemas:
python3 --version
```

Si no tienes Python instalado, descárgalo desde: https://python.org/downloads/

### 2. Clonar o Descargar el Proyecto

Si tienes el proyecto en un repositorio:
```bash
git clone <url-del-repositorio>
cd automatizeExcelhores
```

O simplemente asegúrate de estar en la carpeta del proyecto.

### 3. Crear un Entorno Virtual (Recomendado)

**En Windows:**
```powershell
python -m venv venv
venv\Scripts\activate
```

**En macOS/Linux:**
```bash
python3 -m venv venv
source venv/bin/activate
```

### 4. Instalar Dependencias

```bash
pip install -r requirements.txt
```

Si no existe el archivo `requirements.txt`, instala manualmente:
```bash
pip install flask openpyxl pandas
```

### 5. Verificar la Instalación

Ejecuta las pruebas para asegurar que todo funciona:
```bash
python test_app.py
python test_api.py
```

## 🚀 Ejecutar el Servidor

### Modo Desarrollo (Local)

```bash
python app.py
```

El servidor estará disponible en: http://127.0.0.1:5000

### Modo Producción

Para un entorno de producción, usa un servidor WSGI como Gunicorn:

**Instalar Gunicorn:**
```bash
pip install gunicorn
```

**Ejecutar con Gunicorn:**
```bash
gunicorn -w 4 -b 0.0.0.0:5000 app:app
```

## 🌐 Configuración de Red

### Acceso Local
- URL: http://127.0.0.1:5000
- Solo accesible desde tu computadora

### Acceso en Red Local
Para permitir acceso desde otras computadoras en tu red:

1. Modifica `app.py` en la línea final:
```python
app.run(host='0.0.0.0', port=5000, debug=True)
```

2. Encuentra tu IP local:
   - **Windows:** `ipconfig`
   - **macOS/Linux:** `ifconfig` o `ip addr`

3. Accede desde otras computadoras: http://TU-IP-LOCAL:5000

### Configurar Firewall (Windows)

Si tienes problemas de conexión, permite el puerto en el firewall:

1. Abrir "Windows Defender Firewall"
2. Clic en "Configuración avanzada"
3. "Reglas de entrada" → "Nueva regla"
4. Tipo: Puerto
5. Puerto específico: 5000
6. Permitir conexión
7. Aplicar a todos los perfiles

## 📁 Estructura del Proyecto

```
automatizeExcelhores/
├── app.py                          # Aplicación Flask principal
├── generate_excel_from_csv.py      # Script original (opcional)
├── templates/
│   └── index.html                  # Interfaz web
├── test_app.py                     # Pruebas de conversión
├── test_api.py                     # Pruebas de API
├── requirements.txt                # Dependencias
├── README.md                       # Documentación
└── INSTALACION.md                  # Esta guía
```

## 🔧 Configuración Avanzada

### Variables de Entorno

Puedes configurar variables de entorno para personalizar el comportamiento:

```bash
# Puerto personalizado
export FLASK_PORT=8080

# Modo debug
export FLASK_DEBUG=1

# Tamaño máximo de archivo (en bytes)
export MAX_CONTENT_LENGTH=16777216
```

### Configuración de Producción

Para producción, crea un archivo `config.py`:

```python
import os

class Config:
    SECRET_KEY = os.environ.get('SECRET_KEY') or 'tu-clave-secreta-aqui'
    MAX_CONTENT_LENGTH = 16 * 1024 * 1024  # 16MB
    UPLOAD_FOLDER = 'uploads'
    DEBUG = False
```

## 🐳 Docker (Opcional)

Si prefieres usar Docker, crea un `Dockerfile`:

```dockerfile
FROM python:3.9-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install -r requirements.txt

COPY . .

EXPOSE 5000

CMD ["python", "app.py"]
```

**Construir y ejecutar:**
```bash
docker build -t csv-excel-converter .
docker run -p 5000:5000 csv-excel-converter
```

## 🔍 Solución de Problemas

### Error: "ModuleNotFoundError"
```bash
pip install --upgrade pip
pip install -r requirements.txt
```

### Error: "Permission denied" (Puerto 5000)
```bash
# Usar un puerto diferente
python app.py --port 8080
```

### Error: "Address already in use"
```bash
# Encontrar y terminar el proceso que usa el puerto
netstat -ano | findstr :5000
taskkill /PID <PID> /F
```

### Problemas con archivos grandes
Aumenta el límite en `app.py`:
```python
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024  # 32MB
```

## 📊 Uso de la Aplicación

### Interfaz Web
1. Abre http://127.0.0.1:5000 en tu navegador
2. Arrastra y suelta tu archivo CSV o haz clic para seleccionar
3. Haz clic en "Convertir a Excel"
4. Descarga el archivo Excel generado

### API REST
```bash
curl -X POST -F "file=@tu_archivo.csv" http://127.0.0.1:5000/api/convert --output resultado.xlsx
```

## 📝 Requisitos del Archivo CSV

Tu archivo CSV debe contener estas columnas:
- **Fecha de inicio** (formato: YYYY-MM-DD)
- **Nombre para Mostrar** (nombre de la persona)
- **Tiempo Empleado (h)** (horas trabajadas)
- **Clave** (código del proyecto)
- **Descripción del Trabajo** (descripción de la tarea)

## 🆘 Soporte

Si encuentras problemas:

1. Verifica que todas las dependencias estén instaladas
2. Revisa los logs en la terminal donde ejecutas el servidor
3. Asegúrate de que el archivo CSV tenga el formato correcto
4. Verifica que el puerto 5000 esté disponible

## 📈 Características Implementadas

- ✅ Conversión CSV a Excel con formato profesional
- ✅ Ordenamiento automático por fecha (más antiguo a más reciente)
- ✅ Bordes negros en todas las celdas
- ✅ Ajuste automático de altura para descripciones largas
- ✅ Limpieza automática de nombres (elimina "Externs Vanture")
- ✅ Interfaz web moderna con drag & drop
- ✅ API REST para integración
- ✅ Manejo robusto de errores
- ✅ Validación de datos

## 🔄 Actualizaciones

Para actualizar el proyecto:
1. Respalda tus archivos de configuración
2. Descarga la nueva versión
3. Reinstala las dependencias: `pip install -r requirements.txt`
4. Ejecuta las pruebas: `python test_app.py`

---

¡Listo! Tu servidor de conversión CSV a Excel está configurado y funcionando. 🎉