from docx import Document
from docxcompose.composer import Composer

# Archivos DOCX a unificar
docx_files = [
    'D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/Ficha_ABRIDORES.docx',
    'D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/Ficha_ACEITUNA%20DE%20BOTIJA.docx',
    'D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/Ficha_ACEITUNAS%20NEGRAS%20.docx'
]

# Crear un nuevo documento para el unificado
unified_doc = Document()

# Composer se encargará de unir los documentos
composer = Composer(unified_doc)

for docx_file in docx_files:
    temp_doc = Document(docx_file)
    composer.append(temp_doc)

# Guardar el documento unificado
composer.save('D:/Dev/Fichas/BOT_PRODUCTOS/seleccionFichas/Fichas_Tecnicas_Unificado_Final.docx')

print("Documentos unificados correctamente.")
