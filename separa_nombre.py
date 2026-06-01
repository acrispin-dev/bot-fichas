import openpyxl

# Leer el archivo existente
archivo_xlsm = 'datos_productos.xlsx'
wb = openpyxl.load_workbook(archivo_xlsm)
ws = wb.active

# Crear una nueva hoja para almacenar los datos procesados
ws_nueva = wb.create_sheet(title="Nombres Separados")

# Procesar los nombres y separar el nombre del producto y el nombre científico
for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
    nombre_producto = row[0]
    if '(' in nombre_producto and ')' in nombre_producto:
        producto, nombre_cientifico = nombre_producto.split('(', 1)
        nombre_cientifico = nombre_cientifico.rstrip(')')
        ws_nueva.cell(row=idx, column=1, value=producto.strip())
        ws_nueva.cell(row=idx, column=2, value=nombre_cientifico.strip())
    else:
        ws_nueva.cell(row=idx, column=1, value=nombre_producto.strip())
        ws_nueva.cell(row=idx, column=2, value='')

# Guardar el archivo actualizado
archivo_actualizado = 'datos_productos_actualizado.xlsx'
wb.save(archivo_actualizado)

print(f"Archivo procesado y guardado como {archivo_actualizado}")
