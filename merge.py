import pandas as pd
from fuzzywuzzy import process

# Cargar los datos de los archivos Excel
ruta_datos_modificado = 'Datos_modificado.xlsx'
ruta_lista_productos_nueva = 'Lista_productos.xlsx'

datos_df_modificado = pd.read_excel(ruta_datos_modificado)
lista_productos_df_nueva = pd.read_excel(ruta_lista_productos_nueva)

# Convertir los nombres de los productos a minúsculas para ambas columnas
datos_df_modificado['NOMBRE DEL ALIMENTO'] = datos_df_modificado['NOMBRE DEL ALIMENTO'].str.lower()
lista_productos_df_nueva['NOMBRE DEL ALIMENTO'] = lista_productos_df_nueva['NOMBRE DEL ALIMENTO'].str.lower()

# Realizar la coincidencia exacta
merged_exact = pd.merge(lista_productos_df_nueva, datos_df_modificado, on='NOMBRE DEL ALIMENTO', how='inner')

# Filtrar los que no encontraron coincidencia exacta
no_exact_match = lista_productos_df_nueva[~lista_productos_df_nueva['NOMBRE DEL ALIMENTO'].isin(merged_exact['NOMBRE DEL ALIMENTO'])]

# Función para encontrar la mejor coincidencia
def encontrar_mejor_coincidencia(nombre, lista):
    mejor_coincidencia = process.extractOne(nombre, lista)
    return mejor_coincidencia

# Crear un nuevo DataFrame para almacenar las coincidencias difusas
coincidencias = []

for nombre in no_exact_match['NOMBRE DEL ALIMENTO']:
    mejor_coincidencia = encontrar_mejor_coincidencia(nombre, datos_df_modificado['NOMBRE DEL ALIMENTO'].tolist())
    if mejor_coincidencia and mejor_coincidencia[1] > 80:  # Usar un umbral de 80 para la coincidencia
        coincidencias.append((nombre, mejor_coincidencia[0]))

# Crear un DataFrame con las coincidencias difusas
coincidencias_df = pd.DataFrame(coincidencias, columns=['Nombre_lista', 'Nombre_datos'])

# Renombrar la columna en datos_df_modificado para coincidir con coincidencias_df
datos_df_modificado_renombrado = datos_df_modificado.rename(columns={'NOMBRE DEL ALIMENTO': 'Nombre_datos'})

# Unir los DataFrames basados en las coincidencias difusas
merged_fuzzy = pd.merge(coincidencias_df, datos_df_modificado_renombrado, on='Nombre_datos', how='inner')

# Combinar las coincidencias exactas y difusas
merged_df_final = pd.concat([merged_exact, merged_fuzzy], ignore_index=True)

# Guardar el archivo resultante
archivo_fusionado_final = 'Lista_productos_fusionado_final.xlsx'
merged_df_final.to_excel(archivo_fusionado_final, index=False)

print(f"Datos fusionados y guardados en {archivo_fusionado_final}")
