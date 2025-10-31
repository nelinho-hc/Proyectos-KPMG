from pdf2docx import Converter
from docx import Document
from deep_translator import GoogleTranslator
from docx2pdf import convert
from tkinter.filedialog import askopenfilename
import os

# === CONFIGURACIÓN ===
archivo_pdf = askopenfilename(title="Seleccione el archivo PDF a traducir",
                              filetypes=(('Archivos PDF', '*.pdf'), ('Todos los archivos', '*.*')))
nombre_archivo = os.path.basename(archivo_pdf)
print(nombre_archivo.split('.')[0])
ruta_base = archivo_pdf.replace(nombre_archivo, '')
archivo_docx = ruta_base + nombre_archivo.split('.')[0] + " - Original.docx"
archivo_docx_traducido = ruta_base + nombre_archivo.split('.')[0] + " - Traducido.docx"
archivo_pdf_traducido = ruta_base + "[ES] " + nombre_archivo.split('.')[0] + ".pdf"

# === PASO 1: Convertir PDF a DOCX (con formato) ===
print("🔄 Convirtiendo PDF a Word...")
cv = Converter(archivo_pdf)
cv.convert(archivo_docx, start=0, end=None)
cv.close()

# === PASO 2: Cargar y traducir DOCX ===
print("🌍 Traduciendo contenido del Word...")
doc = Document(archivo_docx)
traductor = GoogleTranslator(source='en', target='es')

for para in doc.paragraphs:
    texto = para.text.strip()
    if texto:
        try:
            para.text = traductor.translate(texto)
        except Exception as e:
            para.text = f"[Error de traducción: {e}]"

# === PASO 3: Guardar el nuevo Word traducido ===
doc.save(archivo_docx_traducido)
print(f"✅ Archivo Word traducido guardado como: {archivo_docx_traducido}")

# === PASO 4: (Opcional) Convertir el nuevo Word a PDF ===
try:
    convert(archivo_docx_traducido, archivo_pdf_traducido)
    print(f"🧾 PDF traducido generado como: {archivo_pdf_traducido}")
except Exception as e:
    print(f"⚠️ No se pudo convertir a PDF automáticamente: {e}")