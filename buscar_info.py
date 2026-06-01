import pandas as pd
from googlesearch import search
from bs4 import BeautifulSoup
import requests

# Cargar el archivo de Excel
file_path = 'datos_nombre_cientifico.xlsx'
df = pd.read_excel(file_path)

# Función para buscar información en internet
def buscar_informacion(nombre_cientifico):
    consulta = f"{nombre_cientifico} color, apariencia, aroma, sabor"
    resultados = search(consulta, num_results=1)
    
    for url in resultados:
        response = requests.get(url)
        soup = BeautifulSoup(response.text, 'html.parser')
        
        # Esta parte puede necesitar ajustes dependiendo de la estructura de la página web
        texto = soup.get_text()
        color = extraer_informacion(texto, 'color')
        apariencia = extraer_informacion(texto, 'apariencia')
        aroma = extraer_informacion(texto, 'aroma')
        sabor = extraer_informacion(texto, 'sabor')
        
        return color, apariencia, aroma, sabor
    
    return None, None, None, None

# Función para extraer información específica del texto
def extraer_informacion(texto, keyword):
    lines = texto.split('\n')
    for line in lines:
        if keyword in line.lower():
            return line.strip()
    return None

# Agregar nuevas columnas al DataFrame
df['Color'] = None
df['Apariencia'] = None
df['Aroma'] = None
df['Sabor'] = None

# Buscar información para cada alimento
for index, row in df.iterrows():
    nombre_cientifico = row['Nombre Cientifico Alimento']
    color, apariencia, aroma, sabor = buscar_informacion(nombre_cientifico)
    df.at[index, 'Color'] = color
    df.at[index, 'Apariencia'] = apariencia
    df.at[index, 'Aroma'] = aroma
    df.at[index, 'Sabor'] = sabor

# Guardar el DataFrame actualizado a un nuevo archivo de Excel
df.to_excel('datos_nombre_cientifico_actualizado.xlsx', index=False)
