from docx import Document
import openpyxl

# Función para extraer nombres de productos de un documento
def extraer_nombres(ruta_documento, encabezados):
    doc = Document(ruta_documento)
    nombres = []
    for table in doc.tables:
        if len(table.rows) > 0 and len(table.rows[0].cells) > 1:
            header_text = table.rows[0].cells[0].text
            if any(encabezado in header_text for encabezado in encabezados):
                product_name = table.rows[0].cells[1].text.upper()
                nombres.append(product_name)
    return nombres

# Rutas de los documentos
documento1 = 'Modelos Fichas1.docx'
documento2 = 'Modelos Fichas2.docx'
documento3 = 'Modelos Fichas3.docx'

# Encabezados posibles
encabezados = ["Nombre del producto", "NOMBRE", "Nombre", "nombre"]

# Extraer nombres de productos de cada documento
nombres_documento1 = extraer_nombres(documento1, encabezados)
nombres_documento2 = extraer_nombres(documento2, encabezados)
nombres_documento3 = extraer_nombres(documento3, encabezados)

# Imprimir los nombres de productos encontrados en cada documento
print("Nombres en documento 1:", nombres_documento1)
print("Nombres en documento 2:", nombres_documento2)
print("Nombres en documento 3:", nombres_documento3)

# Combinar los tres arreglos y eliminar duplicados usando un conjunto (set)
nombres_unicos = list(set(nombres_documento1 + nombres_documento2 + nombres_documento3))

# Imprimir el arreglo único de nombres de productos
print("Nombres únicos de productos:", nombres_unicos)

# Crear un nuevo libro de Excel
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Datos Productos"

# Escribir los nombres únicos en la primera columna
for idx, nombre in enumerate(nombres_unicos, start=1):
    ws.cell(row=idx, column=1, value=nombre)

# Guardar el archivo XLSM
archivo_xlsx = 'datos_productos.xlsx'
wb.save(archivo_xlsx)

print(f"Nombres únicos de productos almacenados en {archivo_xlsx}")

