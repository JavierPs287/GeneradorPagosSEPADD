from sepaxml import SepaDD
import datetime as dt
import pandas as pd
import xml.dom.minidom as minidom
import sys
import os
from dotenv import load_dotenv

# Cargar variables de entorno desde .env
load_dotenv()

"""
GENERADOR ARCHIVOS SEPA EN BASE A UN EXCEL DE PARA MANDATOS DE DÉBITO DIRECTO
Esta aplicación sirve para poder generar archivos SEPA XML para poder automatizar la domicilización
de los cobros de una asociación.

Consta de 2 métodos principales:
    - leer_excel: Lee un archivo Excel con los datos de los recibos a generar.
    - generar_mandato_sepa: Genera el archivo SEPA XML a partir de los datos leídos del Excel.

El otro método es mostrar_ayuda, que muestra información sobre el uso de la aplicación en caso de necesitarla
o en caso de mostrar error

Uso:
    Para su ejecución, contamos con un archivo.bat. Antes de ejecutar nada habría que cambiar dos archivos:
    - .env: Archivo de configuración con las variables de entorno necesarias (en este caso, datos de la asociación).
    - generar_sepa.bat: Cambiar las variables que referencian al mes y al nombre de archivo Excel.
    Una vez hecho esto, ejecutar el archivo .bat para generar el archivo SEPA XML.
    Para evitar problemas, intente ejecutar el .bat como administrador
"""

"""
leer_excel: Método encargado de leer el archivo Excel con los datos de los cobros
"""
def leer_excel(ubicacion_archivo=None, mes=None):
    # Valor por defecto (hay manejador de excepciones, pero por si acaso)
    if mes is None:
        mes = "Enero"
    if ubicacion_archivo is None:
        ubicacion_archivo = os.getenv('ARCHIVO_EXCEL_DEFAULT', 'Archivo recibos.xlsx')
    
    # Lectura del Excel
    df = pd.read_excel(ubicacion_archivo, sheet_name=mes)
    
    # Mensajes de depuración
    # print(f"Total de filas leídas del Excel: {len(df)}")    
    # print("Columnas del Excel:")

    # for col in df.columns:
    #     print(f"  '{col}'")
    # print()

    # Procesamiento del excel
    # 1. Coger solo las filas con valor en 'Recibo' (el resto no tienen que pagar)
    # 2. Seleccionar solo las columnas necesarias
    # 3. Rellenar fechas de mandato vacías con la fecha actual
    if 'Recibo' in df.columns:
        print(f"Filas con valor en 'Recibo': {df['Recibo'].notna().sum()}")
        df = df[df['Recibo'].notna()]        
        df = df[['NombreTitular', 'Apellido1Titular', 'Apellido2Titular', 'NIF titular cuenta', 'Dirección', 'Municipio', 'Codigo Postal', 'Cuenta', 'Recibo', 'Fecha Mandato', 'Concepto']]
        df['Fecha Mandato'] = df['Fecha Mandato'].fillna(pd.Timestamp.today().normalize())
        df = df.reset_index(drop=True)
        
        # Mensajes de depuración
        # print(f"\nFilas finales con recibo: {len(df)}")
        # print(df.head(10))

    return df, mes

"""
generar_mandato_sepa: Método encargado de generar el archivo SEPA XML en base a los datos del DataFrame
"""
def generar_mandato_sepa(df, mes="Enero"):

    # Obtención fecha actual y datos de la asociación desde variables de entorno
    fecha_cobro = dt.datetime.now()
    nombre_asociacion = os.getenv('NOMBRE_ASOCIACION')
    dir1_asociacion = os.getenv('DIRECCION_LINEA1')
    dir2_asociacion = os.getenv('DIRECCION_LINEA2')
    creditor_id = os.getenv('CREDITOR_ID')
    iban_asociacion = os.getenv('IBAN_ASOCIACION')

    # Manejo de errores en caso de no tener variables de entorno
    if not all([nombre_asociacion, dir1_asociacion, dir2_asociacion, creditor_id, iban_asociacion]):
        raise ValueError(
            "\nERROR: Faltan variables de entorno requeridas en el archivo .env\n"
            "Asegúrate de que exista el archivo .env con las siguientes variables:\n"
            "  - NOMBRE_ASOCIACION\n"
            "  - DIRECCION_LINEA1\n"
            "  - DIRECCION_LINEA2\n"
            "  - CREDITOR_ID\n"
            "  - IBAN_ASOCIACION\n"
        )

    # Configuración inicial del SEPA DD
    config = {
        "name": nombre_asociacion,
        "IBAN": iban_asociacion,
        "batch": True,
        "creditor_id": creditor_id,
        "currency": "EUR",
        "address": {
            "lines": [dir1_asociacion, dir2_asociacion],
            "country": "ES"
        },
        "payment_info_id": f"{mes.upper()} *{fecha_cobro.strftime('%Y-%m-%d')}RCUR",
    }

    # Creación del objeto SepaDD
    sepa = SepaDD(config, schema='pain.008.001.08')

    # Añadir los pagos al SEPA DD
    # 1. Concatenar el nombre completo
    # 2. Generar un payemnt con todos los datos del DataFrame
    # 3. Añadir el payment al SEPA DD  
    for idx, row in df.iterrows():
        nombre_completo = f"{row['NombreTitular']} {row['Apellido1Titular']} {row['Apellido2Titular']}"
        
        payment = {
            "name": nombre_completo.strip().upper(),
            "IBAN": str(row['Cuenta']).replace(" ", ""),
            "amount": int(round(float(row['Recibo']) * 100)),# IMPORTANTE, sepaxml trabaja con céntimos
            "type": "RCUR",
            "collection_date": fecha_cobro.date(),
            "mandate_id": str(row['NIF titular cuenta']),
            "mandate_date": pd.to_datetime(row['Fecha Mandato']).date(),
            "description": str(row['Concepto']),
            "endtoend_id": str(row['NIF titular cuenta']),
            "address": {
                "lines": [
                    str(row['Dirección']).upper() if pd.notna(row['Dirección']) else "",
                    f"{row['Codigo Postal']} {row['Municipio']}" if pd.notna(row['Municipio']) else ""
                ],
                "country": "ES"
            }
        }
        
        sepa.add_payment(payment)

    # Creación del archivo XML
    xml_content = sepa.export()
    
    # Usando minidom identamos el XML para mejor legibilidad
    dom = minidom.parseString(xml_content)
    pretty_xml = dom.toprettyxml(indent="  ", encoding="UTF-8")
    
    # Guardado del archivo XML
    nombre_archivo = f"RECIBOS_{mes.upper()}_{fecha_cobro.strftime('%Y%m%d')}.xml"
    with open(nombre_archivo, 'wb') as f:
        f.write(pretty_xml)
    
    print(f"\nArchivo SEPA generado: {nombre_archivo}")
    print(f"Total de cobros: {len(df)}")
    print(f"Suma total: {df['Recibo'].sum():.2f} EUR")

"""
mostrar_ayuda: Método encargado de mostrar la ayuda sobre el uso de la aplicación
"""
def mostrar_ayuda():
    print("=" * 70)
    print("GENERADOR DE ARCHIVOS SEPA PARA MANDATOS DE DÉBITO DIRECTO")
    print("=" * 70)
    print("\nUSO:")
    print("  python mandatosSepa.py [archivo_excel] [mes]")
    print("\nPARÁMETROS:")
    print("  archivo_excel  - Ruta al archivo Excel (opcional)")
    print("  mes           - Nombre o número del mes (1-12) (opcional)")
    print("\nEJEMPLOS:")
    print('  python mandatosSepa.py')
    print('  python mandatosSepa.py "Recibos.xlsx"')
    print('  python mandatosSepa.py "Recibos.xlsx" 2')
    print('  python mandatosSepa.py "Recibos.xlsx" Febrero')
    print("\nMESES VÁLIDOS:")
    print("  Números: 1-12")
    print("  Nombres: Enero, Febrero, Marzo, Abril, Mayo, Junio,")
    print("           Julio, Agosto, Septiembre, Octubre, Noviembre, Diciembre")
    print("=" * 70)


"""
main: Punto de entrada de la aplicación. Se encarga del manejo de argumentos y excepciones
"""
if __name__ == "__main__":

    # Permite poner los meses tanto en número como en nombre
    meses = {
        "1": "Enero", "2": "Febrero", "3": "Marzo", "4": "Abril",
        "5": "Mayo", "6": "Junio", "7": "Julio", "8": "Agosto",
        "9": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre"
    }
    
    # Mostrar ayudas si la opción es --help
    if len(sys.argv) > 1 and sys.argv[1] in ["-h", "--help", "help", "?"]:
        mostrar_ayuda()
        sys.exit(0)
    
    archivo_excel = None
    mes = None
    
    # Obtención del arhcivo Excel y mes desde argumentos
    try:
        if len(sys.argv) >= 2:
            archivo_excel = sys.argv[1]
        
        if len(sys.argv) >= 3:
            mes_input = sys.argv[2]
            if mes_input.isdigit() and mes_input in meses:
                mes = meses[mes_input]
            else:
                mes = mes_input.capitalize()
        
        print(f"Archivo: {archivo_excel or 'Valor por defecto'}")
        print(f"Mes: {mes or 'Enero (por defecto)'}\n")
        
        df, mes_usado = leer_excel(archivo_excel, mes)
        generar_mandato_sepa(df, mes_usado)

    # Manejo de excepciones    
    except FileNotFoundError as e:
        print(f"\nERROR: Archivo no encontrado")
        print(f"   {e}")
        print(f"\nVerifica que la ruta del archivo sea correcta.")
        print(f"Usa comillas si la ruta contiene espacios.")
        mostrar_ayuda()
        sys.exit(1)
        
    except ValueError as e:
        print(f"\nERROR: La hoja '{mes or 'especificada'}' no existe en el Excel")
        print(f"   {e}")
        print(f"\nHojas disponibles en el archivo:")
        try:
            if archivo_excel:
                xls = pd.ExcelFile(archivo_excel)
            else:
                xls = pd.ExcelFile('C:/Users/Javier/Documents/Banda Pagos/Recibos curso 2025-2026 - Formato nuevo.xlsx')
            for i, hoja in enumerate(xls.sheet_names, 1):
                print(f"  {i}. {hoja}")
        except:
            pass
        mostrar_ayuda()
        sys.exit(1)
        
    except KeyError as e:
        print(f"\nERROR: Columna requerida no encontrada en el Excel")
        print(f"   Falta la columna: {e}")
        print(f"\nAsegúrate de que el Excel tenga las siguientes columnas:")
        print("  - NombreTitular, Apellido1Titular, Apellido2Titular")
        print("  - NIF titular cuenta, Dirección, Municipio, Codigo Postal")
        print("  - Cuenta, Recibo, Fecha Mandato")
        sys.exit(1)
        
    except Exception as e:
        print(f"\nERROR INESPERADO: {type(e).__name__}")
        print(f"   {e}")
        print(f"\nSi el problema persiste, revisa:")
        print("  - Formato del archivo Excel")
        print("  - Datos en las columnas requeridas")
        print("  - Permisos de escritura en la carpeta")
        mostrar_ayuda()
        sys.exit(1)