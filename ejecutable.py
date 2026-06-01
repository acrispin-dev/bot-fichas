import os
import pandas as pd
from openpyxl import load_workbook
import win32com.client as win32
from pdf2docx import Converter
from docx import Document
from docxcompose.composer import Composer

# Rutas de archivos
data_file_path = 'D:/Dev/Fichas/BOT_PRODUCTOS/Datos.xlsx'
template_file_path = 'D:/Dev/Fichas/BOT_PRODUCTOS/Fichas Técnicas Abalfresh.xlsx'
output_dir = 'D:/Dev/Fichas/BOT_PRODUCTOS/fichas1/'
selection_dir = 'D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/'

# Paso 1: Generación de fichas técnicas
def generate_ficha(alimento_data, template_path):
    alimento_name = alimento_data['NOMBRE DEL ALIMENTO']
    nombre_cientifico = alimento_data['NOMBRE CIENTIFICO']
    variedades = alimento_data['Variedades']
    color = alimento_data['Color']
    apariencia = alimento_data['Apariencia']
    aroma = alimento_data['Aroma']
    sabor = alimento_data['Sabor']
    energia = alimento_data['Energía']
    carbohidratos = alimento_data['Carbohidratos totales']
    agua = alimento_data['Agua']
    fibra = alimento_data['Fibra dietaria']
    proteina = alimento_data['Proteínas']
    calcio = alimento_data['Calcio']
    grasa_total = alimento_data['Grasa total']
    hierro = alimento_data['Hierro']

    # Cargar la plantilla
    wb = load_workbook(template_path)
    ws = wb.active

    # Modificar las celdas según las especificaciones
    ws.cell(row=1, column=5, value=f"FICHA TÉCNICA DE {alimento_name} ({nombre_cientifico})")
    ws.cell(row=3, column=3, value=f"{alimento_name} ({nombre_cientifico})")
    ws.cell(row=4, column=3, value=f"{variedades}")
    ws.cell(row=6, column=3, value=f"{color}")
    ws.cell(row=7, column=3, value=f"{apariencia}")
    ws.cell(row=8, column=3, value=f"{aroma}")
    ws.cell(row=9, column=3, value=f"{sabor}")
    ws.cell(row=11, column=4, value=energia)
    ws.cell(row=11, column=11, value=carbohidratos)
    ws.cell(row=12, column=4, value=agua)
    ws.cell(row=12, column=11, value=fibra)
    ws.cell(row=13, column=4, value=proteina)
    ws.cell(row=13, column=11, value=calcio)
    ws.cell(row=14, column=4, value=grasa_total)
    ws.cell(row=14, column=11, value=hierro)

    # Guardar la nueva ficha
    ficha_file_name = f"Ficha_{alimento_name}.xlsx"
    ficha_file_path = os.path.join(output_dir, ficha_file_name)
    wb.save(ficha_file_path)
    print(f"Ficha creada: {ficha_file_name}")
    return ficha_file_path

# Leer los datos del archivo de alimentos
data_df = pd.read_excel(data_file_path)

# Generar fichas técnicas y guardar las rutas
xlsx_files = [generate_ficha(row, template_file_path) for index, row in data_df.iterrows()]

# Paso 2: Conversión de archivos XLSX a PDF
pdf_files = []
for file in xlsx_files:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    wb = excel.Workbooks.Open(file)
    
    output_file = file.replace('.xlsx', '.pdf')
    pdf_files.append(output_file)
    wb.ExportAsFixedFormat(0, output_file)
    wb.Close()
    excel.Quit()

print("Archivos convertidos a PDF:", pdf_files)

# Paso 3: Conversión de archivos PDF a DOCX
docx_files = []
for pdf_file in pdf_files:
    docx_file = pdf_file.replace('.pdf', '.docx')
    docx_files.append(docx_file)
    
    cv = Converter(pdf_file)
    cv.convert(docx_file, start=0, end=None)
    cv.close()

print("Archivos convertidos a DOCX:", docx_files)

# Paso 4: Unificación de archivos DOCX
unified_doc = Document()
composer = Composer(unified_doc)

for docx_file in docx_files:
    temp_doc = Document(docx_file)
    composer.append(temp_doc)

unified_doc_path = os.path.join(selection_dir, 'Fichas_Tecnicas_Unificado_Final.docx')
composer.save(unified_doc_path)

print(f"Documentos unificados correctamente en {unified_doc_path}.")
