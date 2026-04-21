# Generador de Informes de Espirometría

Aplicación de escritorio para agilizar la generación de informes médicos de espirometría computarizada. Desarrollada para uso en hospitales y centros de salud.

## 🎯 Propósito

Esta aplicación fue creada para agilizar el flujo de trabajo en el hospital donde trabajo, permitiendo generar informes de espirometría de forma rápida y estructurada. Beneficia tanto al personal médico como a secretaría, permitiendo tener los informes de los pacientes e historial clínico disponibles más rápidamente.

## ✨ Características

- **Generación rápida de informes**: Crea documentos Word con un solo clic
- **Interfaz intuitiva**: Diseñada con CustomTkinter para facilitar el uso
- **Soporte para múltiples patrones respiratorios**: Normal, Obstructivo, Restrictivo, Mixto
- **Test de broncodilatador**: Opción para marcar resultados positivos
- **Carga por Excel**: Procesamiento de lotes de pacientes desde archivos Excel
- **Caminata de 6 minutos**: Integración opcional con test de esfuerzo
- **Informes para mutual**: Generación automática de documentos adicionales para mutuales
- **Texto grande y legible**: Optimizado para pacientes mayores con mejor espaciado y tipografía

## � Capturas de Pantalla

### Interfaz Principal
Interfaz moderna con tema oscuro, diseñada para facilitar el ingreso de datos médicos.

![Interfaz Principal](screenshots/01-interfaz-principal.png)

### Flujo de Trabajo Completo
Formulario completado con datos de paciente, patrón obstructivo moderado y opción de broncodilatador positivo marcada.

![Formulario Completo](screenshots/02-formulario-completo.png)

### Generación Exitosa
Confirmación de informes generados correctamente, listos para entregar al paciente.

![Generación Exitosa](screenshots/03-generacion-exitosa.png)

## �📋 Requisitos

- Python 3.8+
- Windows 7 o superior

## 🚀 Instalación

### Opción 1: Ejecutable (Recomendado)
1. Descargar `GeneradorInformesRespiratorios.exe` desde la carpeta `dist/`
2. Colocar en la ubicación deseada
3. Ejecutar directamente

### Opción 2: Desde código fuente
```bash
# Clonar repositorio
git clone https://github.com/TU_USUARIO/GeneradorInformesRespiratorios.git
cd GeneradorInformesRespiratorios

# Instalar dependencias
pip install -r requirements.txt

# Ejecutar
python main.py
```

## 📦 Dependencias

```
customtkinter>=5.0.0
python-docx>=0.8.11
pandas>=1.5.0
openpyxl>=3.0.0
```

## 📝 Uso

1. **Ingresar datos del paciente**: Nombre, DNI, médico derivante
2. **Completar valores**: SO2, FC
3. **Seleccionar patrón**: Normal, Obstructivo, Restrictivo o Mixto
4. **Marcar opciones**: Broncodilatador positivo, incluir caminata, etc.
5. **Generar informe**: Click en "Generar Informe" o cargar desde Excel

Los informes se guardan automáticamente en la carpeta `Informes/AAAA-MM-DD/`

## 🏥 Contexto de Uso

Aplicación desarrollada para uso profesional en hospitales y centros de salud donde se realizan estudios de función respiratoria. Facilita:

- Reducción del tiempo de generación de informes
- Estandarización de formatos
- Mejor organización del historial clínico
- Flujo de trabajo optimizado entre médicos y personal administrativo

## 🔧 Estructura del Proyecto

```
espiro/
├── main.py                      # Aplicación principal
├── requirements.txt             # Dependencias
├── README.md                    # Este archivo
├── dist/
│   └── GeneradorInformesRespiratorios.exe  # Ejecutable
└── Informes/                    # Carpeta de salida (generada automáticamente)
```

## 📄 Licencia

Uso interno / Propietario

## 👤 Autor

Desarrollado por un profesional de la salud para optimizar el trabajo diario en el hospital.

---

*Optimizando el flujo de trabajo médico, un informe a la vez.*
