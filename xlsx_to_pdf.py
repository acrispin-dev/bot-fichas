import win32com.client as win32
import os

excel_files = [
    'D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/Ficha_ABRIDORES.xlsx',
    'D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/Ficha_ACEITUNA DE BOTIJA.xlsx',
    'D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/Ficha_ACEITUNAS NEGRAS .xlsx'
]

pdf_files = []

for file in excel_files:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    wb = excel.Workbooks.Open(file)
    
    output_file = file.replace('.xlsx', '.pdf')
    pdf_files.append(output_file)
    wb.ExportAsFixedFormat(0, output_file)
    wb.Close()
    excel.Quit()

print("Archivos convertidos a PDF:", pdf_files)
