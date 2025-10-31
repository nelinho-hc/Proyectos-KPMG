import pdfplumber
import fitz
import pytesseract
import io
import tkinter as tk
import os
import re
import time
import openpyxl
from PIL import Image
from openpyxl.styles import Alignment, PatternFill
from tkinter.filedialog import askdirectory, askopenfilename, askopenfilenames

# Ruta de Tesseract en Windows
pytesseract.pytesseract.tesseract_cmd = r"Tesseract-OCR\tesseract.exe"

datos_iniciales = ['RUC', 'Social', 'Declaración', 'Período', 'Presentación', 'Orden']
casillas_ventas = ['100', '101', '102', '103', '106', '127', '105', '109', '112', '131']
casillas_compras = ['107', '108', '156', '157', '110', '111', '113', '114', '115', '116', '117', '119',
                           '120', '122', '173', '178']
casillas_det_deuda = ['140', '145', '184', '171', '168', '164', '179', '176', '165', '185', '187', '188']
casillas_renta = ['301', '312', '380', '315']
casillas_det_deuda_ivap = ['353', '351', '352', '347', '683', '342', '343', '344']
casillas_det_deuda_renta = ['303', '304', '326', '327', '305', '328', '306', '317', '319', '324']

def imprimir_presentacion():

    print("KPMG")
    print("TAX COMPLIANCE")
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("¡Bienvenidos a AutoVouching!")
    time.sleep(1)
    print("Esta aplicación ha sido elaborada con el objetivo de automatizar los procesos de Vouching.")
    print("Por favor, siga las indicaciones del manual 'Instructivo de uso de la herramienta AutoVouching'.")
    print("Para cualquier consulta, contactarse con el área de TAX LAB.")
    print("Elaborado por Nelinho Hurtado.")
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------")

def seleccionar_plantilla_excel():

    print("Seleccione la plantilla en Excel para iniciar el proceso de Vouching (Formato KPMG).")

    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    excel_plantilla_vouching_path =  askopenfilename(
        title = "Seleccione la plantilla en Excel para iniciar el proceso de Vouching (Formato KPMG)",
        filetypes = (("Archivos de Excel", "*.xlsx;*.xls"), ("Todos los archivos", "*.*"))
    )

    return excel_plantilla_vouching_path

def seleccionar_pdfs():

    print("Seleccione los archivos PDF (Formato PDT 621) para iniciar el proceso de Vouching.")
    time.sleep(1)

    archivos_path = askopenfilenames(
        title = "Seleccione los archivos PDF para iniciar el proceso de Vouching",
        filetypes = (("Archivos PDF", "*.pdf"), ("Todos los archivos", "*.*"))
    )

    lista_archivos_path = list(archivos_path)

    return lista_archivos_path

def seleccionar_carpeta():

    print("Seleccione la carpeta donde desee guardar el archivo Excel.")
    time.sleep(1)
    
    carpeta_nuevo_excel_path =  askdirectory(title = "Seleccione la carpeta donde desee guardar el archivo Excel.")

    return carpeta_nuevo_excel_path

def ocr_convertir_pdf(input_path, output_path):

    custom_config = r'--oem 3 --psm 6'
    # print(f'Procesando PDF: {input_path}')
    # print(f'Guardando en: {output_path}')
    
    try:
        with fitz.open(input_path) as pdf:
            with fitz.open() as output:
                for page_num in range(len(pdf)):
                    try:
                        # Cargar la página actual
                        page = pdf.load_page(page_num)
                        
                        # Extraer la imagen de la página con mayor resolución
                        pix = page.get_pixmap(dpi=300)  
                        
                        # Convertir la imagen a escala de grises
                        img = Image.open(io.BytesIO(pix.tobytes())).convert('L')
                        
                        # Realizar OCR con idioma español y configuración personalizada
                        text = pytesseract.image_to_pdf_or_hocr(img, extension='pdf', lang='spa', config=custom_config)
                        
                        # Crear un nuevo PDF desde el texto extraído
                        text_pdf = fitz.open("pdf", text)
                        
                        # Añadirlo como página en el documento de salida
                        output.insert_pdf(text_pdf)
                        
                    except Exception as e:
                        print(f"Error procesando la página {page_num} de {input_path}: {e}")
                        
                # Guardar el nuevo PDF con texto extraído
                output.save(output_path)
                # print(f'Texto extraído y guardado en: {output_path}')

    except Exception as e:
        print(f'Error procesando el archivo {input_path}: {e}')

def eliminar_archivos(ruta_carpeta):

    for archivo in os.listdir(ruta_carpeta):
        ruta_archivo = os.path.join(ruta_carpeta, archivo)
        if os.path.isfile(ruta_archivo) or os.path.islink(ruta_archivo):
            while True:
                try:
                    os.unlink(ruta_archivo)
                    break
                except:
                    print(f"El archivo {ruta_archivo} se encuentra abierto")
                    input('Cierre el archivo y presione ENTER para continuar.')

def extraer_texto(ruta):

    with pdfplumber.open(ruta) as archivo:

        texto = ''

        for pagina in archivo.pages:
            texto += pagina.extract_text() + "\n"

    return texto

def extraer_datos(texto, lista_casillas):
    
    lista_datos = []

    for casilla in lista_casillas:
        contador = 0

        for linea in texto.splitlines():
            lista_temp = linea.split()
            indice = 0
            for elemento in lista_temp:
                if elemento.isdigit():
                    if elemento == casilla:
                        contador += 1
                        try:
                            valor = lista_temp[indice + 1]

                            if valor.endswith(',') or valor.endswith('.'):
                                valor = lista_temp[indice + 1] + lista_temp[indice + 2]
                                
                            if valor.isdigit() and valor in lista_casillas:
                                valor = ''
                        except:
                            valor = ''

                        if (valor != '') and not(valor.replace('.', '').isdigit()):
                            valor = re.search(r'[\d,]+(\.\d+)?', valor)[0]

                        lista_datos.append(valor)
                indice = indice + 1

        if contador == 0:
            valor = ''
            lista_datos.append(valor)

    return lista_datos

def extraer_datos_2(texto, lista_casillas, lista_casillas_2):

    lista_datos_2 = []

    for linea in texto.splitlines():
        lista_temp = linea.split()
        for casilla in lista_casillas:
            indice = 0
            for elemento in lista_temp:
                if elemento.isdigit():
                    if elemento == casilla:
                        try:
                            valor = lista_temp[indice + 1]
                            if valor.isdigit() and (valor in lista_casillas or valor in lista_casillas_2):
                                valor = ''
                        except:
                            valor = ''

                        if (valor != '') and not(valor.replace('.', '').isdigit()):
                            valor = re.search(r'[\d,]+(\.\d+)?', valor)[0]

                        lista_datos_2.append(valor)
                indice = indice + 1

    return lista_datos_2

def extraer_datos_iniciales(texto):
    
    bandera = False

    if not texto.splitlines()[0].startswith('SUNAT'):
        contador_temp = 0
        for linea in texto.splitlines():
            if not linea.startswith('SUNAT'):
                contador_temp += 1
            else:
                break

        texto = texto.splitlines()[contador_temp:]
        bandera = True

    # Fijar el texto para los datos iniciales
    indice_final = 0
    if bandera == False:
        for i in texto.splitlines():
            if 'igv cuenta propia' in i.lower():
                break
            indice_final += 1
        texto_di = texto.splitlines()[:indice_final]
    
    else:
        for i in texto:
            if 'igv cuenta propia' in i.lower():
                break
            indice_final += 1
        texto_di = texto[:indice_final]

    lista_datos_iniciales = []
    index = 0

    for linea in texto_di:
        lista_temp = linea.split()
        indice = 0

        for elemento in lista_temp:

            if elemento.lower() == 'original' or elemento.lower() == 'rectificatoria':
                dato_tipoDeclaracion = elemento

            if elemento.lower() == 'ruc' or elemento.lower() == 'ruc:':
                dato_ruc = lista_temp[indice + 1]

            elif elemento.lower() == 'social' or elemento.lower() == 'social:':
                index_dec = lista_temp.index('Período')
                dato_razonSocial = ' '.join(lista_temp[indice + 1 : index_dec])

            elif elemento.lower() == 'período' or elemento.lower() == 'período:':
                valor = lista_temp[indice + 1]

                if valor.isdigit():
                    dato_periodo = valor
                    
            elif elemento.lower() == 'presentación' or elemento.lower() == 'presentación:':
                try:
                    dato_fechaPres = lista_temp[indice + 1]

                except:
                    dato_fechaPres = texto_di[index-1].split()[-1]

            elif elemento.lower() == 'orden' or elemento.lower() == 'orden:':
                valor = lista_temp[indice + 1]
                if not valor.isdigit():
                    valor = lista_temp[indice + 2]
                dato_numOrden = valor

            indice = indice + 1

        index += 1

    lista_datos_iniciales = list((dato_ruc, dato_razonSocial, dato_periodo, dato_numOrden,
                                 dato_fechaPres, dato_tipoDeclaracion))
    return lista_datos_iniciales

def obtener_periodo(periodo_pdt):

    periodo_pdt = str(periodo_pdt)

    anio_periodo = periodo_pdt[:4]
    mes_periodo = periodo_pdt[4:]

    if mes_periodo == '01':
        mes = 'Ene-'
    elif mes_periodo == '02':
        mes = 'Feb-'
    elif mes_periodo == '03':
        mes = 'Mar-'
    elif mes_periodo == '04':
        mes = 'Abr-'
    elif mes_periodo == '05':
        mes = 'May-'
    elif mes_periodo == '06':
        mes = 'Jun-'
    elif mes_periodo == '07':
        mes = 'Jul-'
    elif mes_periodo == '08':
        mes = 'Ago-'
    elif mes_periodo == '09':
        mes = 'Set-'
    elif mes_periodo == '10':
        mes = 'Oct-'
    elif mes_periodo == '11':
        mes = 'Nov-'
    elif mes_periodo == '12':
        mes = 'Dec-'
    else:
        mes = 'Mes-'

    if int(anio_periodo) >= 2000:
        anio = int(anio_periodo) - 2000
        anio = str(anio)
    elif int(anio_periodo) < 2000:
        anio = int(anio_periodo) - 1900
        anio = str(anio)
    else:
        anio = '00'

    periodo = mes + anio

    return periodo

def escribir_datos_iniciales(lista, hoja, fila):

    if hoja.title == 'IGV':

        hoja['B' + str(fila)] = lista[2]    # Periodo - Mes
        hoja['C' + str(fila)] = lista[5]    # Tipo de declaración
        hoja['AU' + str(fila)] = lista[4]   # Fecha de presentación
        hoja['AW' + str(fila)] = lista[3]   # Número de orden

    elif hoja.title == 'PAC':

        hoja['B' + str(fila)] = lista[2]   # Periodo - Mes
        hoja['C' + str(fila)] = lista[5]   # Tipo de declaración
        hoja['T' + str(fila)] = lista[4]   # Fecha de presentación
        hoja['V' + str(fila)] = lista[3]   # Número de orden

def escribir_datos(lista, hoja, fila, columna_inicio, columna_fin):

    columna_inicio_indice = openpyxl.utils.column_index_from_string(columna_inicio)
    columna_final_indice = openpyxl.utils.column_index_from_string(columna_fin)

    columnas_filtrar_1 = [28, 30, 31, 42]
    rango_columnas = range(columna_inicio_indice, columna_final_indice + 1)
    indice = 0

    for i in rango_columnas:

        if hoja.title == 'IGV':
            if i in columnas_filtrar_1:
                continue

        celda = openpyxl.utils.get_column_letter(i) + str(fila)
        hoja[celda] = lista[indice]

        indice += 1

def main():

    fila_hoja_1 = 16
    fila_hoja_2 = 13

    carpeta_temp = 'PDF_OCR_Temp'
    lista_ocr_pdf_path = []

    filas_hoja1_RUC_distinto = []
    filas_hoja2_RUC_distinto = []

    # Presentación de la aplicación
    imprimir_presentacion()
    time.sleep(2)
    print("SELECCIÓN DE PLANTILLA EXCEL, DOCUMENTOS PDT 621 Y CARPETA DONDE SERÁ GUARDADO EL ARCHIVO RESULTANTE\n")
    time.sleep(1)

    # Selección de la plantilla Excel de Vouching (PDT 621)

    plantilla_vouching_path = seleccionar_plantilla_excel()

    if not plantilla_vouching_path:
        print('No se seleccionó ninguna plantilla de Excel. La aplicación se detendrá.')
        return
    else:
        print("Plantilla de Vouching PDT 621 seleccionada correctamente.")

    time.sleep(1)

    # Selección de los documentos PDF a analizar

    lista_archivos_path = seleccionar_pdfs()

    if not lista_archivos_path:
        print('No se seleccionaron documentos PDF para iniciar el análisis. La aplicación se detendrá.')
        return
    else:
        print("Documentos PDF cargados correctamente.")

    time.sleep(1)

    # Selección de carpeta para el archivo final

    carpeta_nuevo_excel_path = seleccionar_carpeta()

    if not carpeta_nuevo_excel_path:
        print('No se seleccionó ninguna carpeta para guardar el archivo final. La aplicación se detendrá.')
        return
    else:
        print("Carpeta seleccionada correctamente.")

    time.sleep(1)

    # Abrir el archivo Excel
    libro = openpyxl.load_workbook(plantilla_vouching_path)

    # PRIMERA HOJA (IGV Ventas, IGV Compras y Determinación de la Deuda)

    hoja_1 = libro["Sheet1"]
    hoja_1.title = "IGV"

    # SEGUNDA HOJA (Renta y Pago a Cuenta)

    hoja_2 = libro["Sheet2"]
    hoja_2.title = "PAC"

    # Iterar con cada ruta de los archivos
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("CONVERSIÓN DE ARCHIVOS PDF A TEXTO MEDIANTE OCR\n")
    time.sleep(2)

    contador_temp = 0

    for archivo_pdf_path in lista_archivos_path:

        # Se probará si el archivo PDF contiene texto o imágenes
        texto_temp = extraer_texto(archivo_pdf_path)
        try:
            if (len(texto_temp) > 0) and (('SUNAT' in texto_temp.splitlines()[0]) or ('SUNAT' in texto_temp.splitlines()[1])):
                lista_ocr_pdf_path.append(archivo_pdf_path)
                print(f"Archivo con texto: '{os.path.basename(archivo_pdf_path)}'")

            elif ((len(texto_temp) > 0) and (texto_temp.splitlines()[0].startswith('Constancia Formulario'))):
                lista_ocr_pdf_path.append(archivo_pdf_path)
                print(f"Archivo con texto: '{os.path.basename(archivo_pdf_path)}'")

            else:
                nombre = os.path.basename(archivo_pdf_path)[:-4].replace('.', '_')
                ruta = os.path.dirname(archivo_pdf_path)

                nuevo_nombre = '[OCR] ' + nombre + '.pdf'
                nueva_carpeta = ruta + '/' + carpeta_temp

                if not os.path.exists(nueva_carpeta):
                    print("Creando carpeta 'PDF_OCR_Temp'.")
                    os.makedirs(nueva_carpeta)
                else:
                    if contador_temp == 0:
                        eliminar_archivos(nueva_carpeta)

                nueva_ruta = nueva_carpeta + '/' + nuevo_nombre
                lista_ocr_pdf_path.append(nueva_ruta)
                ocr_convertir_pdf(archivo_pdf_path, nueva_ruta)

                contador_temp += 1
                print(f"Archivo generado {contador_temp}: '{nuevo_nombre}'")

        except:
            nombre = os.path.basename(archivo_pdf_path)
            ruta = os.path.dirname(archivo_pdf_path)

            # nuevo_nombre = '[OCR] ' + nombre.split(sep = '.')[0] + '.pdf'
            # nueva_carpeta = ruta + '/' + carpeta_temp

            # if not os.path.exists(nueva_carpeta):
            #     print("Creando carpeta 'PDF_OCR_Temp'.")
            #     os.makedirs(nueva_carpeta)
            # else:
            #     if contador_temp == 0:
            #         eliminar_archivos(nueva_carpeta)

            # nueva_ruta = nueva_carpeta + '/' + nuevo_nombre
            # lista_ocr_pdf_path.append(nueva_ruta)
            # ocr_convertir_pdf(archivo_pdf_path, nueva_ruta)

            contador_temp += 1
            print(f"Error al generar el archivo: '{nombre}'")

    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("EJECUTANDO EL PROCESO DE VOUCHING\n")
    time.sleep(2)

    for ocr_pdf in lista_ocr_pdf_path:
        
        try:
            texto = extraer_texto(ocr_pdf)
            lista_datos_iniciales = extraer_datos_iniciales(texto)
            lista_datos_ventas = extraer_datos(texto, casillas_ventas)
            lista_datos_compras = extraer_datos(texto, casillas_compras)
            lista_det_deuda = extraer_datos_2(texto, casillas_det_deuda, casillas_det_deuda_ivap)
            lista_datos_renta = extraer_datos(texto, casillas_renta)
            lista_det_deuda_renta = extraer_datos(texto, casillas_det_deuda_renta)

            # AJUSTE A LOS DATOS

            # DATOS INICIALES
            lista_datos_iniciales[2] = obtener_periodo(lista_datos_iniciales[2])

            # RENTA
            coeficiente = lista_datos_renta[2]
            porcentaje = lista_datos_renta[3]

            if (coeficiente == '') and (porcentaje.replace('.', '').isdigit()):
                coef = porcentaje
            elif (coeficiente.replace('.', '').isdigit()) and (porcentaje == ''):
                coef = coeficiente
            elif (coeficiente.replace('.', '').isdigit()) and (porcentaje.replace('.', '').isdigit()):
                coeficiente_fl = float(coeficiente)
                porcentaje_fl = float(porcentaje)/100

                if coeficiente_fl >= porcentaje_fl:
                    coef = coeficiente_fl
                else:
                    coef = porcentaje_fl

            nueva_lista_renta = list([lista_datos_renta[0], str(coef), lista_datos_renta[1]])

            # Escritura de datos

            if fila_hoja_1 == 16:
                hoja_1['B4'] = lista_datos_iniciales[1]
                hoja_1['B5'] = 'RUC: ' + lista_datos_iniciales[0]

                dato_ruc = lista_datos_iniciales[0]
                dato_razon_social = lista_datos_iniciales[1]

                hoja_2['B4'] = lista_datos_iniciales[1]
                hoja_2['B5'] = 'RUC: ' + lista_datos_iniciales[0]

            escribir_datos_iniciales(lista = lista_datos_iniciales, hoja = hoja_1, fila = fila_hoja_1)
            escribir_datos(lista = lista_datos_ventas, hoja = hoja_1, fila = fila_hoja_1, columna_inicio = 'D', columna_fin = 'M')
            escribir_datos(lista = lista_datos_compras, hoja = hoja_1, fila = fila_hoja_1, columna_inicio = 'N', columna_fin = 'AF')
            escribir_datos(lista = lista_det_deuda, hoja = hoja_1, fila = fila_hoja_1, columna_inicio = 'AG', columna_fin = 'AS')

            escribir_datos_iniciales(lista = lista_datos_iniciales, hoja = hoja_2, fila = fila_hoja_2)
            escribir_datos(lista = nueva_lista_renta, hoja = hoja_2, fila = fila_hoja_2, columna_inicio = 'D', columna_fin = 'F')
            escribir_datos(lista = lista_det_deuda_renta, hoja = hoja_2, fila = fila_hoja_2, columna_inicio = 'G', columna_fin = 'P')

            # Detección de filas con RUC distinto
            if lista_datos_iniciales[0] != dato_ruc:
                filas_hoja1_RUC_distinto.append(fila_hoja_1)
                filas_hoja2_RUC_distinto.append(fila_hoja_2)

            fila_hoja_1 += 1
            fila_hoja_2 += 1

            print(f"Documento '{os.path.basename(ocr_pdf)}' evaluado.")

        except:
            print(f"El archivo '{os.path.basename(ocr_pdf)}' presenta inconsistencias.")
            continue

    # Pintado de rojo las filas con RUC distinto
    color_rojo = PatternFill(start_color = 'FF0000', end_color = 'FF0000', fill_type = 'solid')

    if len(filas_hoja1_RUC_distinto) != 0:
            print("Se encontraron documentos PDT 621 con RUC distinto, cuyas filas serán pintadas de rojo.")
            for fila in filas_hoja1_RUC_distinto:
                for celda in hoja_1[fila]:
                    celda.fill = color_rojo

    if len(filas_hoja2_RUC_distinto) != 0:

        for fila in filas_hoja2_RUC_distinto:
            for celda in hoja_2[fila]:
                celda.fill = color_rojo

    #Guardar el archivo Excel

    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("GUARDADO DEL ARCHIVO EXCEL FINAL\n")
    time.sleep(2)

    nuevo_nombre_excel = dato_razon_social + " - Vouching (PDT 621).xlsx"
    excel_final_path = os.path.join(carpeta_nuevo_excel_path, nuevo_nombre_excel)
    print(f"Se creó el archivo '{nuevo_nombre_excel}'")
    print(f"en la ruta '{carpeta_nuevo_excel_path}'")
    time.sleep(1)

    while True:
        try:
            libro.save(excel_final_path)
            print("\n¡Vouching finalizado con éxito!\n")
            break
        except:
            print("El archivo Excel se encuentra abierto.")
            input("Cierre el archivo, y presione Enter.")

if __name__ == "__main__":

    main()
    time.sleep(2)