# Generador de Archivos SEPA 💶

Sistema automático para generar archivos SEPA XML para mandatos de débito directo, facilitando la gestión de cobros domiciliados de asociaciones.

## 📋 Descripción

Esta aplicación permite generar archivos SEPA XML compatibles con el estándar `pain.008.001.08` a partir de datos almacenados en un archivo Excel. Ideal para asociaciones que necesitan automatizar el proceso de cobro de cuotas mensuales mediante domiciliación bancaria.

## ✨ Características

- ✅ Generación automática de archivos SEPA XML
- ✅ Lectura de datos desde Excel con múltiples hojas (una por mes)
- ✅ Configuración mediante variables de entorno (`.env`)
- ✅ Validación automática de datos
- ✅ Formato XML embellecido para mejor legibilidad
- ✅ Gestión automática de entorno virtual de Python
- ✅ Manejo robusto de errores con mensajes descriptivos
- ✅ Soporte para mandatos recurrentes (RCUR)

## 🚀 Instalación

### Requisitos Previos

- **Python 3.8+** instalado en el sistema
- **pip** (incluido con Python)
- **Excel** con los datos de los recibos

### Pasos

1. **Clonar o descargar** este repositorio en tu equipo

2. **Configurar variables de entorno** - Crear un archivo `.env` en la raíz del proyecto:

```env
# Datos de la asociación
NOMBRE_ASOCIACION={Nombre de la asociación}
DIRECCION_LINEA1={Linea 1 dirección de la empresa (calle y numero)}
DIRECCION_LINEA2={Linea 2 dirección de la empresa (localidad y Código Postal)}
CREDITOR_ID={Id acreedor SEPA (consultar con el banco)}
IBAN_ASOCIACION={Iban de la asociación que realiza el pago}

# Archivo Excel por defecto (opcional)
ARCHIVO_EXCEL_DEFAULT=Archivo recibos.xlsx
```

3. **Configurar el archivo Excel** - Debe contener hojas con los nombres de los meses y las siguientes columnas:
   - `NombreTitular`
   - `Apellido1Titular`
   - `Apellido2Titular`
   - `NIF titular cuenta`
   - `Dirección`
   - `Municipio`
   - `Codigo Postal`
   - `Cuenta` (IBAN)
   - `Recibo` (importe en euros)
   - `Fecha Mandato`

4. **Configurar el script batch** - Editar `generar_sepa.bat` y actualizar las variables:

```bat
set ARCHIVO_EXCEL={Archivo recibos}.xlsx
set MES={Mes pago (nombre de la hoja en el Excel)}
```

## 📖 Uso

### Opción 1: Ejecutar con el Script Batch (Recomendado)

1. Editar las variables en `generar_sepa.bat`
2. Ejecutar el archivo haciendo doble clic (preferiblemente como administrador)
3. El script:
   - Verificará la instalación de Python
   - Creará un entorno virtual temporal
   - Instalará las dependencias automáticamente
   - Generará el archivo SEPA
   - Limpiará el entorno temporal

```bash
generar_sepa.bat
```

### Opción 2: Ejecutar Directamente con Python

```bash
# Instalar dependencias manualmente
pip install -r requirements.txt

# Ejecutar el script
python mandatosSepa.py "Recibos.xlsx" Enero

# Ver ayuda
python mandatosSepa.py --help
```

### Parámetros

```bash
python mandatosSepa.py [archivo_excel] [mes]
```

- **archivo_excel** (opcional): Ruta al archivo Excel con los datos
- **mes** (opcional): Nombre del mes o número (1-12)

### Ejemplos

```bash
# Usar valores por defecto
python mandatosSepa.py

# Especificar solo el archivo
python mandatosSepa.py "Recibos 2026.xlsx"

# Especificar archivo y mes por número
python mandatosSepa.py "Recibos.xlsx" 2

# Especificar archivo y mes por nombre
python mandatosSepa.py "Recibos.xlsx" Febrero
```

## 📁 Estructura del Proyecto

```
Generador archivo SEPA/
├── mandatosSepa.py        # Script principal de generación
├── generar_sepa.bat       # Script batch para Windows
├── requirements.txt       # Dependencias de Python
├── README.md             # Este archivo
└── .env                  # Configuración (no incluido en el repositorio)
```

## 📦 Dependencias

Las dependencias se instalan automáticamente con el script batch o manualmente desde `requirements.txt`:

- `sepaxml==2.7.0` - Generación de archivos SEPA
- `pandas==3.0.0` - Lectura y procesamiento de Excel
- `openpyxl` - Soporte para archivos .xlsx
- `python-dotenv==1.0.0` - Carga de variables de entorno
- Otras dependencias auxiliares

## 📤 Salida

El script genera un archivo XML con el siguiente formato de nombre:

```
RECIBOS_[MES]_[FECHA].xml
```

Ejemplo: `RECIBOS_ENERO_20260203.xml`

El archivo contiene:
- Información del acreedor (asociación)
- Lista de todos los cobros del mes
- Datos completos de cada deudor
- Referencias de mandato SEPA

### Información mostrada al finalizar:

```
Archivo SEPA generado: RECIBOS_ENERO_20260203.xml
Total de cobros: 45
Suma total: 2250.00 EUR
```

## ⚠️ Validaciones

El script realiza las siguientes validaciones automáticas:

- ✅ Existencia del archivo Excel
- ✅ Existencia de la hoja del mes especificado
- ✅ Presencia de todas las columnas requeridas
- ✅ Valores válidos en la columna "Recibo"
- ✅ Configuración completa de variables de entorno
- ✅ Formato válido de IBANs

## 🔧 Solución de Problemas

### Error: "Python no está instalado o no está en el PATH"
- Instala Python desde [python.org](https://www.python.org/downloads/)
- Marca la opción "Add Python to PATH" durante la instalación

### Error: "Archivo no encontrado"
- Verifica la ruta del archivo Excel
- Usa comillas si la ruta contiene espacios
- Asegúrate de que el archivo está en la ubicación correcta

### Error: "La hoja no existe en el Excel"
- Verifica que el nombre del mes coincida con el nombre de la hoja
- Los nombres de mes son sensibles a mayúsculas/minúsculas

### Error: "Faltan variables de entorno requeridas"
- Verifica que el archivo `.env` existe
- Comprueba que todas las variables estén definidas
- Asegúrate de que el archivo `.env` está en la misma carpeta que el script

### Error: "Columna requerida no encontrada"
- Revisa que tu Excel tenga todas las columnas necesarias
- Verifica que los nombres de las columnas coincidan exactamente

## 📝 Notas Importantes

1. **Fecha de mandato**: Si una fila no tiene fecha de mandato, se usa la fecha actual automáticamente
2. **Solo filas con recibo**: Solo se procesan las filas que tienen un valor en la columna "Recibo"
3. **Importes en céntimos**: Internamente, los importes se convierten a céntimos (requerido por SEPA)
4. **Backup**: Se recomienda mantener copias de seguridad de los archivos generados
5. **Validación bancaria**: El IBAN se valida en el formato, pero no se comprueba su validez real

## 👤 Autor

**Javier Plaza Sánchez** - [javplazasanchez@gmail.com](mailto:javplazasanchez@gmail.com)

Realizado originalmente para automatizar los pagos SEPA de la Asociación Musical Argés

## 📄 Licencia

Este proyecto es de uso interno para la asociación
En caso de necesitar usar esta aplicación, contactar con el autor de la aplicación

## ❓ Dudas

En caso de tener cualquier duda sobre el uso o modificaciones de la aplicación, contactar con el autor

## 🔄 Historial de Cambios

### Versión 1.0
- Generación automática de archivos SEPA
- Lectura desde Excel con múltiples hojas
- Configuración mediante variables de entorno
- Script batch con instalación automática de dependencias
- Manejo robusto de errores

---

**¿Necesitas ayuda?** Ejecuta `python mandatosSepa.py --help` para ver la ayuda completa.
