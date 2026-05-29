import sys
import subprocess
import os

def main():
    try:
        import docx
    except ImportError:
        print("Instalando python-docx para generar el archivo de prueba...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
        import docx

    print("Generando archivo prueba_duplicados.docx...")
    doc = docx.Document()
    
    doc.add_heading("Documento de Prueba para DupliCheck", level=1)
    
    doc.add_paragraph(
        "Este es el primer párrafo de prueba en Word. Sirve para verificar la importación de "
        "archivos DOCX en la herramienta local DupliCheck. Debe tener longitud suficiente."
    )
    
    doc.add_paragraph(
        "Este párrafo está repetido en el documento de Word de manera intencional. Queremos ver si "
        "el analizador de Mammoth extrae correctamente este bloque de texto y lo marca como "
        "duplicado en la interfaz gráfica con sus respectivas estadísticas."
    )
    
    doc.add_paragraph(
        "Este es un párrafo único e independiente que sirve como texto intermedio para separar "
        "los párrafos duplicados y verificar el orden de aparición en el visualizador del documento."
    )
    
    doc.add_paragraph(
        "Este párrafo está repetido en el documento de Word de manera intencional. Queremos ver si "
        "el analizador de Mammoth extrae correctamente este bloque de texto y lo marca como "
        "duplicado en la interfaz gráfica con sus respectivas estadísticas."
    )
    
    doc.add_paragraph(
        "Este es el párrafo de cierre de nuestro documento de prueba para Word."
    )
    
    # Save in current directory (detector_duplicados)
    doc.save(os.path.join(os.path.dirname(__file__), "prueba_duplicados.docx"))
    print("¡Archivo generado con éxito!")

if __name__ == "__main__":
    main()
