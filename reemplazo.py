import pandas as pd
from openpyxl import load_workbook

# Cargar los datos de los archivos
data_file_path = 'Datos.xlsx'
template_file_path = 'Fichas Técnicas Abalfresh.xlsx'

# Leer los datos del archivo de alimentos
data_df = pd.read_excel(data_file_path)

# Función para generar una ficha técnica para cada alimento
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
    wb.save(f"D:/Dev/Fichas/BOT_PRODUCTOS/fichas/{ficha_file_name}")
    print(f"Ficha creada: {ficha_file_name}")

# Generar fichas técnicas para cada alimento en el archivo de datos
for index, row in data_df.iterrows():
    generate_ficha(row, template_file_path)