from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options
from bs4 import BeautifulSoup
import urllib.request, urllib.parse, urllib.error
import time
import openpyxl
import threading
import tkinter as tk
from tkinter.filedialog import askdirectory, askopenfilename
from tkinter import messagebox
import os
import shutil
from pathlib import Path
import zipfile
import json

# Definición de las líneas de texto de los códigos de aduana

codigos_aduana = ['019', '019 Tumbes', '028', '028 Talara', '037', '037 Sullana', '046','046 Paita',
                  '055','055 Chiclayo', '064','064 Eten', '073', '073 Pacasmayo', '082', '082 Salaverry',
                  '091', '091 Chimbote', '109', '109 Huacho', '118','118 Marítima del Callao',
                  '127', '127 Pisco', '136', '136 San Juan', '145','145 Mollendo - Matarani', 
                  '154', '154 Arequipa', '163', '163 Ilo', '172', '172 Tacna', '181', '181 Puno',
                  '190', '190 Cuzco', '280', '280 Puerto Maldonado', '127', '217 Pucallpa',
                  '226', '226 Iquitos', '235', '235 Aerea del Callao', '244', '244 Postal de Lima',
                  '271', '271 Tarapoto', '262', '262 Desaguadero', '299', '299 La Tina', '370', '370 Chancay']

# Definición de los conceptos empleados

lista_conceptos = ['3.1.  AD/VALOREM', '3.2.  DERECHO ESPECIFICO', '3.3.  IMP. SELECTIVO CONSUMO', '3.4.  IMP. PROMOCION MUNICIPAL',
                   '3.5.  IMP. GENERAL A LA VENTA', '3.6.  DERECHO ANTIDUMPING', '3.7.  TASA SERVICIO DESPACHO', '3.8.  RECARGO NUMERACION',
                   '3.9.  SOBRETASA ADICIONAL']

lista_conceptos_2 = ['AD/VALOREM', 'DERECHO ESPECFICO', 'IMP. SELECTIVO CONSUMO', 'IMP. GENERAL A LA VENTA', 'IMP. PROMOCION MUNICIPAL', 
                   'DERECHO ANTIDUMPING', 'TASA DE DESPACHO ADUANERO', 'SOBRETASA ADICIONAL', 'IPM ADICIONAL']

lista_claves = ['AD/VALOREM', 'DERECHO ESPECIFICO', 'ISC', 'IPM', 'IGV', 'DERECHO ANTIDUMPING',
                'TASA SERVICIO DESPACHO', 'IPM ADICIONAL', 'SOBRETASA ADICIONAL']

lista_claves_2 = ['TOTAL LIQUIDACIÓN', 'ÚLTIMO DÍA DE PAGO', 'FECHA DE CANCELACIÓN', 'BANCO DE CANCELACIÓN']

def imprimir_presentacion():

    print("KPMG")
    print("TAX COMPLIANCE")
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("¡Bienvenidos a DUA_QueryExtractor!")
    time.sleep(1)
    print("Esta aplicación ha sido elaborada con el objetivo de automatizar la extracción de datos de las consultas de DUA.")
    print("Por favor, siga las indicaciones del manual 'Instructivo de uso de la herramienta DUA_QueryExtractor'.")
    print("Para cualquier consulta, contactarse con el área de TAX LAB.")
    print("Elaborado por Nelinho Hurtado.")
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")

def imprimir_indicaciones():

    print("INDICACIONES:")
    time.sleep(1)
    print("1. La aplicación requerirá que se ejecuten ventanas automatizadas del navegador Microsoft Edge en segundo plano.")
    print("Por favor, no las cierre ni minimice hasta que finalice el proceso de extracción de datos. Puede continuar con sus")
    print("labores y seguir navegando a través de otra ventana de Edge mientras el programa sigue ejecutándose.\n")
    time.sleep(1)
    print("2. En algunas ocasiones, el Token de seguridad suele aparecer después de iniciar el proceso automatizado. Para")
    print("solucionar este inconveniente, se esperará un tiempo de 2 segundos antes de volver a intentar el ingreso de nuevas")
    print("entradas. Si el problema persiste, se repetirá el proceso hasta que los datos correspondientes carguen correctamente.\n")
    time.sleep(1)
    print("3. El tiempo de ejecución total varía de acuerdo a la velocidad con la que cargan las páginas web: puede oscilar")
    print("entre 5 y 10 segundos por cada consulta DUA. La mayoría de las consultas tarda solo el tiempo mínimo en ser procesada.")
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")

def seleccionar_driver_zip():

    print("Seleccione la carpeta comprimida ZIP del controlador Edge (EdgeDriver) que descargó con el enlace proporcionado.")
    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    driver_zip_path = askopenfilename(
        title = "Seleccione la carpeta comprimida ZIP del controlador Edge (EdgeDriver)",
        filetypes = (("Archivos ZIP", "*.zip"), ("Todos los archivos", "*.*"))
    )

    return driver_zip_path

def obtenerUltimaVersionEdgeDriver():

    url = 'https://developer.microsoft.com/en-us/microsoft-edge/tools/webdriver?form=MA13LH'
    link_nuevo_driver = url

    with urllib.request.urlopen(url) as response:

    # Verificar que la solicitud fue exitosa

        html_content = response.read().decode('utf-8')
        soup = BeautifulSoup(html_content, 'html.parser')

        # Obtener todo el texto del HTML
        texto_completo = soup.get_text(separator=' ', strip=True)
        lista_texto = texto_completo.split()

        # Obtener la versión más reciente del driver de Edge

        indice = 0

        for linea in lista_texto:

            if "Stable" in linea:
                indice_estable = indice

            elif "Beta" in linea:
                indice_beta = indice
                break

            indice = indice + 1

        lista_nuevaVersion = lista_texto[indice_estable:indice_beta+1]

        indice = 0
        driver_version = "0.0.0.0"

        for elemento in lista_nuevaVersion:

            if "Version" in elemento:
                driver_version = lista_nuevaVersion[indice + 1]
                break

            indice = indice + 1

        link_nuevo_driver = "https://msedgedriver.azureedge.net/" + driver_version + "/edgedriver_win64.zip"

    return link_nuevo_driver

def descargarExtraerZipEdge(nombre_carpeta_driver):

    ruta_carpeta_driver = Path(nombre_carpeta_driver)

    linkUltimaVersionDriver = obtenerUltimaVersionEdgeDriver()
    time.sleep(1)
    print("Deberá descargar la versión más reciente del controlador Edge.")
    time.sleep(1)
    print("Para ello, presione CTRL+CLIC en el siguiente enlace:")
    print(linkUltimaVersionDriver, "\n")
    time.sleep(1)
    input("Una vez descargada la carpeta comprimida, presione Enter para continuar: ")

    # Seleccionar el archivo zip descargado

    while True:
        driver_zip_path = seleccionar_driver_zip()

        if driver_zip_path:
            print("Carpeta comprimida ZIP seleccionada correctamente.")
            break

    # Descomprimir el archivo zip seleccionado

    print("\nExtrayendo los elementos de la carpeta ZIP seleccionada.")

    if os.path.exists(driver_zip_path):
        with zipfile.ZipFile(driver_zip_path, 'r') as zip_ref:
            zip_ref.extractall(ruta_carpeta_driver)

    # Eliminar el archivo zip
    # os.remove(ruta_archivo_zip)

def verificar_carpeta_driver():

    # Verificar si la carpeta "edgedriver_win64" existe en el directorio actual
    nombre_carpeta_driver = 'edgedriver_win64'
    ruta_carpeta_driver = Path(nombre_carpeta_driver)

    if ruta_carpeta_driver.is_dir():

        time.sleep(1)
        print(f"La carpeta '{nombre_carpeta_driver}' existe.")
        esCarpetaCreada = False
        
    else:
        time.sleep(1)
        print(f"La carpeta '{nombre_carpeta_driver}' no existe.")
        descargarExtraerZipEdge(nombre_carpeta_driver)
        time.sleep(1)
        print(f"Carpeta '{nombre_carpeta_driver}' creada correctamente en el entorno de trabajo.")
        time.sleep(1)
        print("La carpeta creada contiene la versión más reciente del controlador de Edge.")
        time.sleep(1)
        esCarpetaCreada = True

    return esCarpetaCreada

def obtener_celda(columna, fila):

    celda = columna + str(fila)

    return celda

def inicializar_driver(driver_path):

    edge_options = Options()
    edge_options.add_argument('--ignore-certificate-errors')
    #edge_options.add_argument('--headless')  # Ejecutar en modo headless (sin interfaz gráfica)
    edge_options.add_argument('--no-sandbox')
    edge_options.add_argument('--disable-dev-shm-usage')
    edge_options.use_chromium = True
    service = EdgeService(driver_path)
    driver = webdriver.Edge(service = service, options = edge_options)

    return driver

def cambiar_valores_dict(diccionario, clave_1, clave_2):

    diccionario[clave_1], diccionario[clave_2] = diccionario[clave_2], diccionario[clave_1]

def extraer_paginas_html(driver, regimen, codigo_aduana, cod_aduana_texto, anio, numero_declaracion):

    if regimen.lower() == "importacion definitiva":
        regimen = "Importación Definitiva"

    elif (regimen.lower() == "importacion de envios de entrega rapida"
    or regimen.lower() == "importacion de envios de entrega rápida"
    or regimen.lower() == "importacion de envíos de entrega rapida"
    or regimen.lower() == "importacion de envíos de entrega rápida"
    or regimen.lower() == "importación de envios de entrega rapida"
    or regimen.lower() == "importación de envios de entrega rápida"
    or regimen.lower() == "importación de envíos de entrega rapida"
    or regimen.lower() == "importación de envíos de entrega rápida"):
        regimen = "Importación de Envíos de Entrega Rápida"

    # Error de token de seguridad
    alerta_token = 'El Token de seguridad no es válido, vuelva a intentarlo en unos minutos...'

    soup = None
    soup_2 = None
    intentos = 0

    while True:

        url = "https://ww3.sunat.gob.pe/aduanas/informli/ildua.htm"

        try:
            driver.get(url)

            while True:

                # time.sleep(0.5)
                # driver.refresh()

                # Selección de Régimen Asociado
                time.sleep(0.1)
                regimen_asociado = Select(driver.find_element(By.ID, "sel_cod_regimen"))
                regimen_asociado.select_by_visible_text(regimen)
                
                # Selección del Código de Aduana
                time.sleep(0.1)
                codigo_aduana_web = Select(driver.find_element(By.NAME, "codaduana"))
                codigo_aduana_web.select_by_visible_text(cod_aduana_texto)

                # Ingresar el año
                time.sleep(0.1)
                anio_input = driver.find_element(By.NAME, "anoprese")
                anio_input.clear()
                anio_input.send_keys(anio)

                # Ingresar el número de declaración
                time.sleep(0.1)
                numero_declaracion_input = driver.find_element(By.NAME, "numecorre")
                numero_declaracion_input.clear()
                numero_declaracion_input.send_keys(numero_declaracion)

                # Clic en el botón "Consultar"
                time.sleep(0.1)
                boton_consultar = driver.find_element(By.XPATH, '//input[@value="Consultar"]')
                boton_consultar.click()

                # Espera un momento para que la siguiente página cargue
                time.sleep(1)
                
                # Obtener el contenido HTML de la primera ventana
                html_temp = driver.page_source

                # Formatear el HTML usando BeautifulSoup
                soup = BeautifulSoup(html_temp, 'html.parser')

                primera_linea = soup.find_all('b')[2].text.strip()

                if 'no existe' in primera_linea:
                    intentos = 0
                    soup = None
                    soup_2 = None
                    return (soup, soup_2)

                elif primera_linea != alerta_token:
                    intentos = 0
                    break

                elif primera_linea == alerta_token:
                    print("Problemas con la extracción de datos debido al Token de seguridad. Reintentado en 2 segundos.")
                    intentos = intentos + 1
                    time.sleep(3)
                    if intentos >= 3:
                        print("La alerta del Token de seguridad apareció 3 veces, por lo que se cerrará la ventana y se abrirá una nueva.")
                        driver.quit()
                        time.sleep(2)
                        intentos = 0
                    #driver.refresh()
                    driver.get(url)
                    driver.refresh()

            if ((regimen.lower() == "importación definitiva") | (regimen.lower() == "importacion definitiva")):

                # Ingreso a TRIBUTOS
                enlace_tributos = driver.find_element(By.XPATH, '//a[@href="javascript:tributos()"]')
                enlace_tributos.click()

                # Espera un momento para que la siguiente página cargue
                time.sleep(0.5)

                # Cambiar el foco a la nueva ventana emergente
                main_window = driver.current_window_handle
                for handle in driver.window_handles:
                    if handle != main_window:
                        popup_window = handle
                        break
                    
                time.sleep(0.1)
                driver.switch_to.window(popup_window)

                # Obtener el contenido HTML de la ventana emergente
                html_tributos = driver.page_source

                # Formatear el HTML usando BeautifulSoup
                soup = BeautifulSoup(html_tributos, 'html.parser')

                # Cierra la ventana emergente y vuelve a la ventana principal
                time.sleep(0.1)
                driver.close()
                time.sleep(0.1)
                driver.switch_to.window(main_window)
                time.sleep(0.1)

                # Partidas arancelarias
                cod_regimen = '10'
                cod_anio = (str(anio))[2:]
                consulta = codigo_aduana + cod_anio + cod_regimen + numero_declaracion
                url_pa = "https://ww3.sunat.gob.pe/ol-ad-itconsultadua/RPSGDui?ndui=" + consulta
                
                driver.get(url_pa)

                # Espera un momento para que la siguiente página cargue
                time.sleep(0.5)
                
                # Obtener el contenido HTML de la primera ventana
                html_pa = driver.page_source

                # Formatear el HTML usando BeautifulSoup
                soup_2 = BeautifulSoup(html_pa, 'html.parser')

            elif ((regimen.lower() == "importación de envíos de entrega rápida") |
                    (regimen.lower() == "importacion de envios de entrega rapida")):
                
                soup_2 = None

        except:
            pass

        if soup is not None:
            break

    return (soup, soup_2)

def seleccionar_plantilla_excel():

    print("Seleccione la plantilla en Excel para iniciar el proceso de Vouching DUA.")

    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    excel_plantilla_DUA_path =  askopenfilename(
        title = "Seleccione la plantilla en Excel para iniciar el proceso de Vouching DUA",
        filetypes = (("Archivos de Excel", "*.xlsx;*.xls"), ("Todos los archivos", "*.*"))
    )

    return excel_plantilla_DUA_path

def seleccionar_txt():

    print("Seleccione el documento de texto que contenga los datos de entrada para realizar las consultas de DUA.")
    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    txt_path = askopenfilename(
        title = "Seleccione el documento de texto que contenga los datos de entrada para realizar las consultas de DUA",
        filetypes = (("Archivos TXT", "*.txt"), ("Todos los archivos", "*.*"))
    )

    return txt_path

def seleccionar_carpeta_final():

    print("Seleccione la carpeta donde desee guardar el archivo Excel.")
    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    carpeta_final_path =  askdirectory(title = "Seleccione la carpeta donde desee guardar el archivo Excel.")

    return carpeta_final_path

def escribir_datos_excel(hoja_1, hoja_2, fila_hoja_1, fila_hoja_2, tupla):

    fila_inicial = 10
    fila_inicial_2 = 8
    columna_tipo = 'B'
    columna_regimen = 'C'
    columna_cod_aduana = 'D'
    columna_anio = 'E'
    columna_numero_dec = 'F'
    columna_len_dua = 'G'
    columna_importador = 'H'
    columna_fecha_num = 'I'
    lista_columnas_conceptos = ['J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R']
    lista_columnas_conceptos_2 = ['S', 'T', 'U', 'V']
    iteraciones = 0

    # Escritura de los datos extraídos en el archivo Excel

    dato_razon_social = tupla[0]
    dato_ruc = tupla[1]
    tipo = tupla[2]
    regimen = tupla[3]
    codigo_aduana = tupla[4]
    anio = tupla[5]
    numero_declaracion = tupla[6]
    len_dua = tupla[7]
    dato_fecha_num = tupla[8]
    datos_tributos = tupla[9]
    datos_tributos_2 = tupla[10]
    lista_partidas_arancelarias = tupla[11]
    declaracion_dua = tupla[12]
    concatenado = tupla[13]
    lista_descripcion_pa = tupla[14]

    if fila_hoja_1 == fila_inicial:
        celda_RS = obtener_celda('B', 4)
        hoja_1[celda_RS] = dato_razon_social
        celda_RUC = obtener_celda('B', 5)
        hoja_1[celda_RUC] = dato_ruc

    # Datos ingresados (TXT)
    celda_tipo = obtener_celda(columna_tipo, fila_hoja_1)
    hoja_1[celda_tipo] = tipo
    celda_regimen = obtener_celda(columna_regimen, fila_hoja_1)
    hoja_1[celda_regimen] = regimen
    celda_cod_aduana = obtener_celda(columna_cod_aduana, fila_hoja_1)
    hoja_1[celda_cod_aduana] = codigo_aduana
    celda_anio = obtener_celda(columna_anio, fila_hoja_1)
    hoja_1[celda_anio] = anio
    celda_numero_dec = obtener_celda(columna_numero_dec, fila_hoja_1)
    hoja_1[celda_numero_dec] = numero_declaracion
    celda_len_dua = obtener_celda(columna_len_dua, fila_hoja_1)
    hoja_1[celda_len_dua] = len_dua

    # Datos iniciales
    celda_importador = obtener_celda(columna_importador, fila_hoja_1)
    hoja_1[celda_importador] = dato_razon_social
    celda_fecha_num = obtener_celda(columna_fecha_num, fila_hoja_1)
    hoja_1[celda_fecha_num] = dato_fecha_num

    # Datos extraídos Tributos (HTML)
    indice_columna = 0
    for concepto, secciones in datos_tributos.items():
        columna_concepto = lista_columnas_conceptos[indice_columna]
        celda_dato = obtener_celda(columna_concepto, fila_hoja_1)
        hoja_1[celda_dato] = secciones['CANTIDAD A PAGAR']
        indice_columna = indice_columna + 1

    indice_columna_2 = 0
    for texto, valor in datos_tributos_2.items():
        columna_concepto = lista_columnas_conceptos_2[indice_columna_2]
        celda_dato = obtener_celda(columna_concepto, fila_hoja_1)
        hoja_1[celda_dato] = valor
        indice_columna_2 = indice_columna_2 + 1

    # Partidas arancelarias (Hoja 2)

    if fila_hoja_2 == fila_inicial_2:
        celda_RS = obtener_celda('B', 4)
        hoja_2[celda_RS] = dato_razon_social
        celda_RUC = obtener_celda('B', 5)
        hoja_2[celda_RUC] = dato_ruc

    if len(lista_partidas_arancelarias) > 0:

        iteraciones = 0
        for (partida_arancelaria, descripcion_pa) in zip(lista_partidas_arancelarias, lista_descripcion_pa):
            celda_numero_dua = obtener_celda('C', fila_hoja_2)
            hoja_2[celda_numero_dua] = declaracion_dua
            celda_serie = obtener_celda('D', fila_hoja_2)
            hoja_2[celda_serie] = codigo_aduana
            celda_anio_hoja2 = obtener_celda('E', fila_hoja_2)
            hoja_2[celda_anio_hoja2] = anio
            celda_DAM = obtener_celda('F', fila_hoja_2)
            hoja_2[celda_DAM] = numero_declaracion
            celda_concatenado = obtener_celda('G', fila_hoja_2)
            hoja_2[celda_concatenado] = concatenado
            celda_partida_arancelaria = obtener_celda('H', fila_hoja_2)
            hoja_2[celda_partida_arancelaria] = partida_arancelaria
            celda_descripcion_pa = obtener_celda('I', fila_hoja_2)
            hoja_2[celda_descripcion_pa] = descripcion_pa

            fila_hoja_2 = fila_hoja_2 + 1
            iteraciones = iteraciones + 1

    return iteraciones

def guardado_parcial(ruta, libro, nombre):

    full_path = os.path.join(ruta, nombre)
    libro.save(full_path)

    nuevo_libro = openpyxl.load_workbook(full_path)
    hoja_1 = nuevo_libro['VOUCHING DUAS']
    hoja_2 = nuevo_libro['PARTIDAS ARANCELARIAS']

    return nuevo_libro, hoja_1, hoja_2

def main():

    imprimir_presentacion()
    time.sleep(2)
    imprimir_indicaciones()
    time.sleep(5)
    print("SELECCIÓN DE PLANTILLA EXCEL, ARCHIVO TXT CON LOS PARÁMETROS DUA Y CARPETA DONDE SERÁ GUARDADO EL ARCHIVO RESULTANTE\n")
    time.sleep(1)
    # Selección de plantilla, archivo TXT y carpeta final

    plantilla_DUA_path = seleccionar_plantilla_excel()

    if not plantilla_DUA_path:
        print('No se seleccionó ninguna plantilla de Excel. La aplicación se detendrá.')
        return
    else:
        print("Plantilla de Vouching DUA seleccionada correctamente.")

    time.sleep(1)

    txt_path = seleccionar_txt()

    if not txt_path:
        print('No se seleccionó ningún archivo TXT. La aplicación se detendrá.')
        return
    else:
        print("Archivo TXT cargado correctamente.")

    time.sleep(1)

    carpeta_final_path = seleccionar_carpeta_final()

    if not carpeta_final_path:
        print('No se seleccionó ninguna carpeta. La aplicación se detendrá.')
        return
    else:
        print("Carpeta seleccionada correctamente.")

    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    print("VERIFICACIÓN DE EXISTENCIA DE LA CARPETA 'EDGEDRIVER_WIN64'\n")
    time.sleep(1)
    print("Se verificará si existe la carpeta 'edgedriver_win64' en la carpeta de trabajo, la cual contiene al controlador")
    print("de Edge necesario para navegar en internet de manera completamente automática, y así realizar las consultas DUA.\n")
    esCarpetaDriverCreada = verificar_carpeta_driver()
    time.sleep(1)
    
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("VERIFICACIÓN DE LA VERSIÓN DEL CONTROLADOR 'EDGEDRIVER'\n")
    time.sleep(1)
    print("Se probará cargando la página web de Google. Por favor, no presione el botón de minimizar o cerrar.")
    time.sleep(2)
    print("Si tiene éxito, se iniciará con el proceso de extracción de datos de las consultas DUA.")
    print("Caso contrario, deberá seguir los pasos para actualizar a la última versión del controlador Edge.")
    time.sleep(2)
    nombre_carpeta_driver = 'edgedriver_win64'
    driver_path = nombre_carpeta_driver + "/msedgedriver.exe"

    while True:

        try:
            driver = inicializar_driver(driver_path)
            driver.get("https://www.google.com/")

            if driver:
                print("\n¡Genial! El controlador de Edge pudo cargar con éxito el portal de la SUNAT.")
                break
        
        except:

            print("\nError al cargar el navegador automatizado de Microsoft Edge.\n")

            if esCarpetaDriverCreada == False:

                # Se elimina la carpeta con la versión anterior del controlador Edge
                shutil.rmtree(nombre_carpeta_driver)
                time.sleep(1)
                print("Se eliminó la carpeta con la versión anterior del controlador Edge.")
                time.sleep(1)
                print("La versión del navegador y/o controlador Edge están desactualizados.\n")
                time.sleep(1)
                print("INICIANDO LA ACTUALIZACIÓN DEL NAVEGADOR DE EDGE.")
                time.sleep(1)
                print("Primero, actualice a la versión más reciente del navegador Edge.")
                time.sleep(1)
                print("Cuando abra el naveagador, diríjase a los tres puntos de la esquina superior derecha.")
                time.sleep(1)
                print("Después, siga la secuencia: Ayuda y comentarios -> Acerca de Microsoft Edge -> Actualizar")
                time.sleep(1)
                print("Una vez actualizado y reiniciado el navegador de Edge, debe aparecer el mensaje: 'Microsoft Edge está actualizado'.")
                time.sleep(1)
                input("Si ya actualizó su navegador, o este ya se encontraba actualizado, presione Enter para continuar: ")

                time.sleep(1)
                print("\nINICIANDO LA ACTUALIZACIÓN DEL CONTROLADOR DE EDGE:")
                descargarExtraerZipEdge(nombre_carpeta_driver)
                time.sleep(1)
                print(f"Carpeta '{nombre_carpeta_driver}' creada correctamente en el entorno de trabajo.")
                time.sleep(1)
                print("La carpeta creada contiene la versión más reciente del controlador de Edge.")
                time.sleep(1)
                print("Reintentando...")

            else:
                time.sleep(1)
                print("La versión del navegador Edge está desactualizado.\n")
                time.sleep(1)
                print("INICIANDO LA ACTUALIZACIÓN DEL NAVEGADOR DE EDGE:")
                time.sleep(1)
                print("Primero, actualice a la versión más reciente del navegador Edge.")
                time.sleep(1)
                print("Cuando abra el naveagador, diríjase a los tres puntos de la esquina superior derecha.")
                time.sleep(1)
                print("Después, siga la secuencia: Ayuda y comentarios -> Acerca de Microsoft Edge -> Actualizar")
                time.sleep(1)
                print("Una vez actualizado y reiniciado el navegador de Edge, debe aparecer el mensaje: 'Microsoft Edge está actualizado'.")
                time.sleep(1)
                input("Si ya actualizó su navegador, o este ya se encontraba actualizado, presione Enter para continuar: ")

    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("INICIO DEL PROCESO DE EXTRACCIÓN DE DATOS DE LAS CONSULTAS DUA - SUNAT.\n")

    # Inicializar Excel
    libro = openpyxl.load_workbook(plantilla_DUA_path)
    hoja_1 = libro['Sheet1']
    hoja_2 = libro['Sheet2']

    # Establecer los parámetros para la escritura de datos extraídos del archivo TXT
    fila_inicial = 10
    fila_inicial_2 = 8
    fila_hoja_1 = fila_inicial
    fila_hoja_2 = fila_inicial_2
    iter_fila_hoja_2 = 0
    lista_partidas_arancelarias = []
    lista_descripcion_pa = []
    lista_filas_errores = []
    declaracion_dua = ""
    concatenado = ""
    error = None
    fallido = False

    #driver = inicializar_driver(driver_path)

    hoja_1.title = 'VOUCHING DUAS'
    hoja_2.title = 'PARTIDAS ARANCELARIAS'

    with open(txt_path, 'r', encoding='utf-8') as archivo_txt:
        lineas = archivo_txt.readlines()

    indice = 1

    for linea in lineas:

        if len(linea) <= 30:
            continue

        lista_entradas = linea.strip().split('|')
        regimen = lista_entradas[0]
        codigo_aduana = lista_entradas[1]

        # Validar que el código de aduana contenga tres dígitos
        try:
            while len(codigo_aduana) < 3:
                codigo_aduana = '0' + codigo_aduana

            indice_codigo = codigos_aduana.index(codigo_aduana)
            cod_aduana_texto = codigos_aduana[indice_codigo + 1]
        except:
            print(f"\n-> Error al procesar el código de aduana {codigo_aduana} de la Fila {indice}.")
            lista_filas_errores.append(indice)
            indice = indice + 1
            continue

        anio = lista_entradas[2]
        numero_declaracion = lista_entradas[3]

        if ((regimen.lower() == "importación definitiva") | (regimen.lower() == "importacion definitiva")):

            # Validar que el número de declaración contenga seis dígitos
            while len(numero_declaracion) < 6:
                numero_declaracion = '0' + numero_declaracion

        elif ((regimen.lower() == "importación de envíos de entrega rápida") |
            (regimen.lower() == "importacion de envios de entrega rapida")):

            # Validar que el número de declaración contenga ocho dígitos
            while len(numero_declaracion) < 8:
                numero_declaracion = '0' + numero_declaracion

        intentos = 0

        while True:

            try:
                # Extracción de códigos HTML
                (soup, soup_2) = extraer_paginas_html(driver, regimen, codigo_aduana, cod_aduana_texto, anio, numero_declaracion)

                if soup is None:
                    print(f"-> Error en la consulta DUA Fila {indice}, código = {codigo_aduana}, número de declaración = {numero_declaracion}.")
                    print("-> La consulta DUA no existe. Se pasará a la siguiente fila.")
                    print(f"-> Se guardan los cambios registrados hasta la Fila {indice-1}.")
                    nombre_temp = f"Temp_DUA_Fila_{indice-1}.xlsx"
                    libro, hoja_1, hoja_2 = guardado_parcial(carpeta_final_path, libro, nombre_temp)
                    lista_filas_errores.append(indice)
                    indice = indice + 1
                    error = None
                    break

                if ((regimen.lower() == "importación definitiva") | (regimen.lower() == "importacion definitiva")):

                    tipo = 50
                    len_dua = 6

                    # Datos TRIBUTOS

                    try:
                        tabla_1 = soup.find('table', {'border': '', 'width': '95%'})
                    except:
                        tabla_1 = soup.find('table')

                    tabla_2 = soup.find('table', {'border': '1', 'width': '50%'})

                    # Crear un diccionario para almacenar los datos
                    datos_tributos_temp = {}
                    datos_tributos_2 = {}

                    # Extraer las filas de la tabla
                    filas_tabla_1 = tabla_1.find_all('tr')
                    fila_datos_numericos = filas_tabla_1[1:-2] # Se omiten los encabezados y las dos últimas filas
                    fila_datos_texto = filas_tabla_1[-2:] # Se guardan las dos últimas filas de la tabla 1

                    # Iterar sobre las filas y extraer los datos
                    for fila_numeros in fila_datos_numericos:
                        celda = fila_numeros.find_all('td')
                        concepto = celda[0].get_text(strip=True)
                        liquidacion = celda[1].get_text(strip=True)
                        liberacion = celda[2].get_text(strip=True)
                        cantidad_a_pagar = celda[3].get_text(strip=True)

                        # Crear un diccionario para cada concepto
                        datos_tributos_temp[concepto] = {

                            "LIQUIDACIÓN": liquidacion,
                            "LIBERACIÓN": liberacion,
                            "CANTIDAD A PAGAR": cantidad_a_pagar
                        }

                    cambiar_valores_dict(datos_tributos_temp, 'SOBRETASA ADICIONAL', 'TASA SERVICIO DESPACHO')
                    cambiar_valores_dict(datos_tributos_temp, 'TASA SERVICIO DESPACHO', 'RECARGO NUMERACION')
                    datos_tributos = dict((clave_ord, valor) for (clave, valor), clave_ord in zip(datos_tributos_temp.items(), lista_claves))

                    # Extracción de los datos de las dos últimas filas de la tabla
                        
                    primera_fila_texto = fila_datos_texto[0]
                    tds = primera_fila_texto.find_all('td')
                    datos_tributos_2["TOTAL LIQUIDADO"] = tds[2].find('b').text.strip()
                    datos_tributos_2["ÚLTIMO DÍA DE PAGO"] = tds[0].find_all('b')[0].text.strip()
                    datos_tributos_2["FECHA DE CANCELACIÓN"] = tds[0].find_all('b')[1].text.strip()
                    #datos_tributos_2["TOTAL LIQUIDADO"] = tds[2].find('b').text.strip()

                    segunda_fila_texto = fila_datos_texto[1]
                    tds = segunda_fila_texto.find_all('td')
                    ente_recaudador = tds[0].find('b').text.strip()
                    if '-' in ente_recaudador:
                        guion = ente_recaudador.find('-')
                        ente_recaudador = ente_recaudador[guion + 1:]
                    datos_tributos_2["ENTE RECAUDADOR"] = ente_recaudador

                    # Partidas arancelarias

                    tablas_2 = soup_2.find_all('table')
                    tabla2_1 = tablas_2[0]
                    tabla2_2 = tablas_2[1]

                    lista_partidas_arancelarias = []
                    lista_descripcion_pa = []

                    indice_fila = 0

                    for filas in tabla2_1('td'):

                        if filas.text == 'FECHA NUMERACION :':
                            dato_fecha_num = tabla2_1('td')[indice_fila + 1].text

                        elif filas.text == '1.3. IMPORTADOR :':
                            ruc = tabla2_1('td')[indice_fila + 1].text
                            indice_ruc = ruc.find('-')
                            dato_ruc = ruc[indice_ruc + 1:]
                            dato_razon_social = tabla2_1('td')[indice_fila + 2].text

                        indice_fila = indice_fila + 1

                    indice_pa = 0
                    for fila in tabla2_2('td'):
                        cantidad_puntos = fila.text.count('.')
                        if cantidad_puntos == 4:
                            try:
                                int(fila.text.replace('.', ''))
                                descripcion_pa = tabla2_2('td')[indice_pa+1].text
                                descripcion_pa = descripcion_pa.replace('¥', 'Ñ').strip()
                                lista_partidas_arancelarias.append(fila.text)
                                lista_descripcion_pa.append(descripcion_pa)
                            except:
                                pass
                        indice_pa = indice_pa + 1

                    declaracion_dua = codigo_aduana + '-' + anio + '-10-' + numero_declaracion + '-00'
                    concatenado = codigo_aduana + anio + numero_declaracion

                    error = 0

                elif ((regimen.lower() == "importación de envíos de entrega rápida") |
                    (regimen.lower() == "importacion de envios de entrega rapida")):

                    tipo = 53
                    len_dua = 8
                    cod_regimen = '28'
                    tablas = soup.find_all('table')

                    # Leer el primer archivo HTML (Ventana principal)

                    indice_fila = 0
                    for fila in tablas[0]('td'):
                        if fila.text == '1.1 Importador/Exportador':
                            dato_razon_social = tablas[0]('td')[indice_fila + 1].text.strip()
                        elif fila.text == '1.2 Código y Documento de Identificación':
                            dato_ruc = tablas[0]('td')[indice_fila + 1].text.strip()[-11:]
                        elif 'Fecha Numeración:' in fila.text:
                            dato_fecha_num = fila.text[18:28]
                        indice_fila = indice_fila + 1

                    # Encontrar el id (numCorredoc) para ingresar a la sección de deuda tributaria

                    script_tags = soup.find_all('script')
                    numCorredoc = None
                    for script in script_tags:
                        if script.string and 'var numCorredoc =' in script.string:
                            start = script.string.find('var numCorredoc =') + len('var numCorredoc =')
                            end = script.string.find(';', start)
                            numCorredoc = script.string[start:end].strip()
                            break

                    link_consulta = ("https://ww3.sunat.gob.pe/cl-ad-itconsultalevante/Consulta.htm?action=cargarConsultaTributoCargo&num_corredoc="
                                        + numCorredoc + "&regimen=" + cod_regimen + "&aduana=" + codigo_aduana + "&anio=" + anio
                                        + "&numero=" + numero_declaracion + "&hdn_num_ctacte=%20&hdn_num_ctacte_desc=")

                    html = urllib.request.urlopen(link_consulta).read()
                    soup_2 = BeautifulSoup(html, 'html.parser')

                    # Leer el segundo archivo HTML (Ventana emergente)
                    # Encontrar los datos dentro de una línea script

                    script_tags = soup_2.find_all('script')
                    diccionario = None
                    for script in script_tags:
                        if script.string and 'var deudaDua =' in script.string:
                            start = script.string.find('var deudaDua =') + len('var deudaDua =')
                            end = script.string.find(';', start)
                            diccionario = script.string[start:end].strip()
                            break

                    diccionario_tributo = json.loads(diccionario)

                    data_tributos = diccionario_tributo['listaTributos']
                    data_tributos_2 = diccionario_tributo['listaPagos']

                    datos_tributos_temp = {}
                    lista_partidas_arancelarias = []

                    for (datos, concepto) in zip(data_tributos, lista_conceptos_2):
                        for clave, valor in datos.items():
                            if clave == 'des_mto_valnorm':
                                liquidacion = valor.strip()
                            elif clave == 'des_mto_valliber':
                                liberacion = valor.strip()
                            elif clave == 'des_mto_valpag':
                                cantidad_a_pagar = valor.strip()
                            elif clave == 'des_fechavence':
                                if valor is not None:
                                    fecha_vencimiento = valor.strip()
                                else:
                                    fecha_vencimiento = valor

                        datos_tributos_temp[concepto] = {
                            "LIQUIDACIÓN": liquidacion,
                            "LIBERACIÓN": liberacion,
                            "CANTIDAD A PAGAR": cantidad_a_pagar
                        }

                    cambiar_valores_dict(datos_tributos_temp, 'IMP. GENERAL A LA VENTA', 'IMP. PROMOCION MUNICIPAL')
                    cambiar_valores_dict(datos_tributos_temp, 'SOBRETASA ADICIONAL', 'IPM ADICIONAL')
                    datos_tributos = dict((clave_ord, valor) for (clave, valor), clave_ord in zip(datos_tributos_temp.items(), lista_claves))

                    datos_tributos_2_temp = {}
                    datos_tributos_2_temp['ÚLTIMO DÍA DE PAGO'] = fecha_vencimiento

                    for clave, valor in data_tributos_2[0].items():
                        if clave == 'des_fec_pago':
                            fecha_cancelacion = valor.strip()
                        elif clave == 'des_mtopagado':
                            total_liquidacion = valor.strip()
                        elif clave == 'des_bcopago':
                            if valor is not None:
                                banco_cancel = valor.strip()
                            else:
                                banco_cancel = valor
                        elif clave == 'des_tipcance':
                            tipo_cancelacion = valor.strip()

                    datos_tributos_2_temp['FECHA DE CANCELACIÓN'] = fecha_cancelacion
                    datos_tributos_2_temp['TOTAL DE LIQUIDACIÓN'] = total_liquidacion
                    
                    if banco_cancel is not None:
                        datos_tributos_2_temp['BANCO DE CANCELACIÓN'] = banco_cancel
                    else:
                        datos_tributos_2_temp['BANCO DE CANCELACIÓN'] = tipo_cancelacion

                    cambiar_valores_dict(datos_tributos_2_temp, 'FECHA DE CANCELACIÓN', 'TOTAL DE LIQUIDACIÓN')
                    cambiar_valores_dict(datos_tributos_2_temp, 'ÚLTIMO DÍA DE PAGO', 'FECHA DE CANCELACIÓN')
                    datos_tributos_2 = dict((clave_ord, valor) for (clave, valor), clave_ord in zip(datos_tributos_2_temp.items(), lista_claves_2))

                    error = 0

            except:
                
                print(f"-> Error en la consulta DUA Fila {indice}, código = {codigo_aduana}, número de declaración = {numero_declaracion}.")
                print("-> Problemas al minimizar la ventana de Edge automatizado. Se cerrará la ventana actual y se abrirá una nueva.")
                error = 1

            finally:
                
                if error == 0:

                    tupla_dua = (dato_razon_social, dato_ruc, tipo, regimen, codigo_aduana, anio,
                                 numero_declaracion, len_dua, dato_fecha_num, datos_tributos, datos_tributos_2,
                                 lista_partidas_arancelarias, declaracion_dua, concatenado, lista_descripcion_pa)
                    iter_fila_hoja_2 = escribir_datos_excel(hoja_1, hoja_2, fila_hoja_1, fila_hoja_2, tupla_dua)

                    print(f"DUA Fila {indice}: Datos extraídos y escritos en Excel correctamente.")
                    indice = indice + 1
                    fila_hoja_1 = fila_hoja_1 + 1
                    fila_hoja_2 = fila_hoja_2 + iter_fila_hoja_2
                    break

                elif error == 1:

                    if intentos < 3:
                        intentos += 1
                        driver.quit()
                        time.sleep(2)
                        driver = inicializar_driver(driver_path)
                        driver.get("https://ww3.sunat.gob.pe/aduanas/informli/ildua.htm")
                    else:
                        driver.quit()
                        time.sleep(2)
                        print(f"-> Se guardan los cambios registrados hasta la Fila {indice-1}.")
                        nombre_temp = f"Temp_DUA_Fila_{indice-1}.xlsx"
                        libro, hoja_1, hoja_2 = guardado_parcial(carpeta_final_path, libro, nombre_temp)
                        driver = inicializar_driver(driver_path)
                        driver.get("https://ww3.sunat.gob.pe/aduanas/informli/ildua.htm")
                        break

    if driver:
        driver.quit()

    if len(lista_filas_errores) > 0:
        tupla_errores = tuple(lista_filas_errores)
        print("No se pudieron extraer los datos de las consultas DUA de las siguientes filas:")
        print(tupla_errores)

    else:
        print("¡Se pudieron extraer los datos de todas las consultas DUA!")

    # Guardar el archivo Excel final
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("GUARDADO DEL ARCHIVO EXCEL FINAL\n")

    while True:
        try:
            nombre_excel = dato_razon_social + " - Consultas DUA.xlsx"
            excel_final_path = os.path.join(carpeta_final_path, nombre_excel)
            libro.save(excel_final_path)
            print("Extracción de datos de las consultas de DUA finalizada con éxito.")
            print(f"Archivo '{nombre_excel}' guardado en la ruta '{carpeta_final_path}'")
            messagebox.showinfo(
                title = "DUA_QueryExtractor",
                message = f"Archivo '{nombre_excel}' guardado en la ruta '{carpeta_final_path}'")
            break

        except:
            print("El archivo Excel se encuentra abierto.")
            entrada = input("Cierre el archivo, y presione Enter. Escriba 'salir' para cerrar el programa: ")
            if entrada.lower() == 'salir':
                break

def main_process(excel_path, txt_path, driver_path, output_dir, progreso, progreso_label):

    try:
        driver = inicializar_driver(driver_path)
        driver.get("https://www.google.com/")

        if driver:
            print("\n¡Genial! El controlador de Edge pudo cargar con éxito el portal de la SUNAT.")
    
    except:
        print("\nError al cargar el navegador automatizado de Microsoft Edge.\n")

    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("INICIO DEL PROCESO DE EXTRACCIÓN DE DATOS DE LAS CONSULTAS DUA - SUNAT.\n")

    # Inicializar Excel
    libro = openpyxl.load_workbook(excel_path)
    hoja_1 = libro['Sheet1']
    hoja_2 = libro['Sheet2']

    # Establecer los parámetros para la escritura de datos extraídos del archivo TXT
    fila_inicial = 10
    fila_inicial_2 = 8
    fila_hoja_1 = fila_inicial
    fila_hoja_2 = fila_inicial_2
    iter_fila_hoja_2 = 0
    lista_partidas_arancelarias = []
    lista_descripcion_pa = []
    lista_filas_errores = []
    declaracion_dua = ""
    concatenado = ""
    error = None

    #driver = inicializar_driver(driver_path)

    hoja_1.title = 'VOUCHING DUAS'
    hoja_2.title = 'PARTIDAS ARANCELARIAS'

    with open(txt_path, 'r', encoding='utf-8') as archivo_txt:
        lineas = archivo_txt.readlines()

    total_filas = len(lineas)
    progreso['maximum'] = total_filas

    indice = 1

    for linea in lineas:

        if len(linea) <= 30:
            continue

        # Actualiza la barra de progreso y el label
        progreso['value'] = indice
        progreso_label.config(text=f"Progreso: {indice}/{total_filas}")
        progreso.update_idletasks()

        lista_entradas = linea.strip().split('|')
        regimen = lista_entradas[0]
        codigo_aduana = lista_entradas[1]

        # Validar que el código de aduana contenga tres dígitos
        try:
            while len(codigo_aduana) < 3:
                codigo_aduana = '0' + codigo_aduana

            indice_codigo = codigos_aduana.index(codigo_aduana)
            cod_aduana_texto = codigos_aduana[indice_codigo + 1]
        except:
            print(f"\n-> Error al procesar el código de aduana {codigo_aduana} de la Fila {indice}.")
            lista_filas_errores.append(indice)
            indice = indice + 1
            continue

        anio = lista_entradas[2]
        numero_declaracion = lista_entradas[3]

        if ((regimen.lower() == "importación definitiva") | (regimen.lower() == "importacion definitiva")):

            # Validar que el número de declaración contenga seis dígitos
            while len(numero_declaracion) < 6:
                numero_declaracion = '0' + numero_declaracion

        elif ((regimen.lower() == "importación de envíos de entrega rápida") |
            (regimen.lower() == "importacion de envios de entrega rapida")):

            # Validar que el número de declaración contenga ocho dígitos
            while len(numero_declaracion) < 8:
                numero_declaracion = '0' + numero_declaracion

        intentos = 0

        while True:

            try:
                # Extracción de códigos HTML
                (soup, soup_2) = extraer_paginas_html(driver, regimen, codigo_aduana, cod_aduana_texto, anio, numero_declaracion)

                if soup is None:
                    print(f"-> Error en la consulta DUA Fila {indice}, código = {codigo_aduana}, número de declaración = {numero_declaracion}.")
                    print("-> La consulta DUA no existe. Se pasará a la siguiente fila.")
                    print(f"-> Se guardan los cambios registrados hasta la Fila {indice-1}.")
                    nombre_temp = f"Temp_DUA_Fila_{indice-1}.xlsx"
                    libro, hoja_1, hoja_2 = guardado_parcial(output_dir, libro, nombre_temp)
                    lista_filas_errores.append(indice)
                    indice = indice + 1
                    error = None
                    break

                if ((regimen.lower() == "importación definitiva") | (regimen.lower() == "importacion definitiva")):

                    tipo = 50
                    len_dua = 6

                    # Datos TRIBUTOS

                    try:
                        tabla_1 = soup.find('table', {'border': '', 'width': '95%'})
                    except:
                        tabla_1 = soup.find('table')

                    tabla_2 = soup.find('table', {'border': '1', 'width': '50%'})

                    # Crear un diccionario para almacenar los datos
                    datos_tributos_temp = {}
                    datos_tributos_2 = {}

                    # Extraer las filas de la tabla
                    filas_tabla_1 = tabla_1.find_all('tr')
                    fila_datos_numericos = filas_tabla_1[1:-2] # Se omiten los encabezados y las dos últimas filas
                    fila_datos_texto = filas_tabla_1[-2:] # Se guardan las dos últimas filas de la tabla 1

                    # Iterar sobre las filas y extraer los datos
                    for fila_numeros in fila_datos_numericos:
                        celda = fila_numeros.find_all('td')
                        concepto = celda[0].get_text(strip=True)
                        liquidacion = celda[1].get_text(strip=True)
                        liberacion = celda[2].get_text(strip=True)
                        cantidad_a_pagar = celda[3].get_text(strip=True)

                        # Crear un diccionario para cada concepto
                        datos_tributos_temp[concepto] = {

                            "LIQUIDACIÓN": liquidacion,
                            "LIBERACIÓN": liberacion,
                            "CANTIDAD A PAGAR": cantidad_a_pagar
                        }

                    cambiar_valores_dict(datos_tributos_temp, 'SOBRETASA ADICIONAL', 'TASA SERVICIO DESPACHO')
                    cambiar_valores_dict(datos_tributos_temp, 'TASA SERVICIO DESPACHO', 'RECARGO NUMERACION')
                    datos_tributos = dict((clave_ord, valor) for (clave, valor), clave_ord in zip(datos_tributos_temp.items(), lista_claves))

                    # Extracción de los datos de las dos últimas filas de la tabla
                        
                    primera_fila_texto = fila_datos_texto[0]
                    tds = primera_fila_texto.find_all('td')
                    datos_tributos_2["TOTAL LIQUIDADO"] = tds[2].find('b').text.strip()
                    datos_tributos_2["ÚLTIMO DÍA DE PAGO"] = tds[0].find_all('b')[0].text.strip()
                    datos_tributos_2["FECHA DE CANCELACIÓN"] = tds[0].find_all('b')[1].text.strip()
                    #datos_tributos_2["TOTAL LIQUIDADO"] = tds[2].find('b').text.strip()

                    segunda_fila_texto = fila_datos_texto[1]
                    tds = segunda_fila_texto.find_all('td')
                    ente_recaudador = tds[0].find('b').text.strip()
                    if '-' in ente_recaudador:
                        guion = ente_recaudador.find('-')
                        ente_recaudador = ente_recaudador[guion + 1:]
                    datos_tributos_2["ENTE RECAUDADOR"] = ente_recaudador

                    # Partidas arancelarias

                    tablas_2 = soup_2.find_all('table')
                    tabla2_1 = tablas_2[0]
                    tabla2_2 = tablas_2[1]

                    lista_partidas_arancelarias = []
                    lista_descripcion_pa = []

                    indice_fila = 0

                    for filas in tabla2_1('td'):

                        if filas.text == 'FECHA NUMERACION :':
                            dato_fecha_num = tabla2_1('td')[indice_fila + 1].text

                        elif filas.text == '1.3. IMPORTADOR :':
                            ruc = tabla2_1('td')[indice_fila + 1].text
                            indice_ruc = ruc.find('-')
                            dato_ruc = ruc[indice_ruc + 1:]
                            dato_razon_social = tabla2_1('td')[indice_fila + 2].text

                        indice_fila = indice_fila + 1

                    indice_pa = 0
                    for fila in tabla2_2('td'):
                        cantidad_puntos = fila.text.count('.')
                        if cantidad_puntos == 4:
                            try:
                                int(fila.text.replace('.', ''))
                                descripcion_pa = tabla2_2('td')[indice_pa+1].text
                                descripcion_pa = descripcion_pa.replace('¥', 'Ñ').strip()
                                lista_partidas_arancelarias.append(fila.text)
                                lista_descripcion_pa.append(descripcion_pa)
                            except:
                                pass
                        indice_pa = indice_pa + 1

                    declaracion_dua = codigo_aduana + '-' + anio + '-10-' + numero_declaracion + '-00'
                    concatenado = codigo_aduana + anio + numero_declaracion

                    error = 0

                elif ((regimen.lower() == "importación de envíos de entrega rápida") |
                    (regimen.lower() == "importacion de envios de entrega rapida")):

                    tipo = 53
                    len_dua = 8
                    cod_regimen = '28'
                    tablas = soup.find_all('table')

                    # Leer el primer archivo HTML (Ventana principal)

                    indice_fila = 0
                    for fila in tablas[0]('td'):
                        if fila.text == '1.1 Importador/Exportador':
                            dato_razon_social = tablas[0]('td')[indice_fila + 1].text.strip()
                        elif fila.text == '1.2 Código y Documento de Identificación':
                            dato_ruc = tablas[0]('td')[indice_fila + 1].text.strip()[-11:]
                        elif 'Fecha Numeración:' in fila.text:
                            dato_fecha_num = fila.text[18:28]
                        indice_fila = indice_fila + 1

                    # Encontrar el id (numCorredoc) para ingresar a la sección de deuda tributaria

                    script_tags = soup.find_all('script')
                    numCorredoc = None
                    for script in script_tags:
                        if script.string and 'var numCorredoc =' in script.string:
                            start = script.string.find('var numCorredoc =') + len('var numCorredoc =')
                            end = script.string.find(';', start)
                            numCorredoc = script.string[start:end].strip()
                            break

                    link_consulta = ("https://ww3.sunat.gob.pe/cl-ad-itconsultalevante/Consulta.htm?action=cargarConsultaTributoCargo&num_corredoc="
                                        + numCorredoc + "&regimen=" + cod_regimen + "&aduana=" + codigo_aduana + "&anio=" + anio
                                        + "&numero=" + numero_declaracion + "&hdn_num_ctacte=%20&hdn_num_ctacte_desc=")

                    html = urllib.request.urlopen(link_consulta).read()
                    soup_2 = BeautifulSoup(html, 'html.parser')

                    # Leer el segundo archivo HTML (Ventana emergente)
                    # Encontrar los datos dentro de una línea script

                    script_tags = soup_2.find_all('script')
                    diccionario = None
                    for script in script_tags:
                        if script.string and 'var deudaDua =' in script.string:
                            start = script.string.find('var deudaDua =') + len('var deudaDua =')
                            end = script.string.find(';', start)
                            diccionario = script.string[start:end].strip()
                            break

                    diccionario_tributo = json.loads(diccionario)

                    data_tributos = diccionario_tributo['listaTributos']
                    data_tributos_2 = diccionario_tributo['listaPagos']

                    datos_tributos_temp = {}
                    lista_partidas_arancelarias = []

                    for (datos, concepto) in zip(data_tributos, lista_conceptos_2):
                        for clave, valor in datos.items():
                            if clave == 'des_mto_valnorm':
                                liquidacion = valor.strip()
                            elif clave == 'des_mto_valliber':
                                liberacion = valor.strip()
                            elif clave == 'des_mto_valpag':
                                cantidad_a_pagar = valor.strip()
                            elif clave == 'des_fechavence':
                                if valor is not None:
                                    fecha_vencimiento = valor.strip()
                                else:
                                    fecha_vencimiento = valor

                        datos_tributos_temp[concepto] = {
                            "LIQUIDACIÓN": liquidacion,
                            "LIBERACIÓN": liberacion,
                            "CANTIDAD A PAGAR": cantidad_a_pagar
                        }

                    cambiar_valores_dict(datos_tributos_temp, 'IMP. GENERAL A LA VENTA', 'IMP. PROMOCION MUNICIPAL')
                    cambiar_valores_dict(datos_tributos_temp, 'SOBRETASA ADICIONAL', 'IPM ADICIONAL')
                    datos_tributos = dict((clave_ord, valor) for (clave, valor), clave_ord in zip(datos_tributos_temp.items(), lista_claves))

                    datos_tributos_2_temp = {}
                    datos_tributos_2_temp['ÚLTIMO DÍA DE PAGO'] = fecha_vencimiento

                    for clave, valor in data_tributos_2[0].items():
                        if clave == 'des_fec_pago':
                            fecha_cancelacion = valor.strip()
                        elif clave == 'des_mtopagado':
                            total_liquidacion = valor.strip()
                        elif clave == 'des_bcopago':
                            if valor is not None:
                                banco_cancel = valor.strip()
                            else:
                                banco_cancel = valor
                        elif clave == 'des_tipcance':
                            tipo_cancelacion = valor.strip()

                    datos_tributos_2_temp['FECHA DE CANCELACIÓN'] = fecha_cancelacion
                    datos_tributos_2_temp['TOTAL DE LIQUIDACIÓN'] = total_liquidacion
                    
                    if banco_cancel is not None:
                        datos_tributos_2_temp['BANCO DE CANCELACIÓN'] = banco_cancel
                    else:
                        datos_tributos_2_temp['BANCO DE CANCELACIÓN'] = tipo_cancelacion

                    cambiar_valores_dict(datos_tributos_2_temp, 'FECHA DE CANCELACIÓN', 'TOTAL DE LIQUIDACIÓN')
                    cambiar_valores_dict(datos_tributos_2_temp, 'ÚLTIMO DÍA DE PAGO', 'FECHA DE CANCELACIÓN')
                    datos_tributos_2 = dict((clave_ord, valor) for (clave, valor), clave_ord in zip(datos_tributos_2_temp.items(), lista_claves_2))

                    error = 0

            except:
                
                print(f"-> Error en la consulta DUA Fila {indice}, código = {codigo_aduana}, número de declaración = {numero_declaracion}.")
                print("-> Problemas al minimizar la ventana de Edge automatizado. Se cerrará la ventana actual y se abrirá una nueva.")
                error = 1

            finally:
                
                if error == 0:

                    tupla_dua = (dato_razon_social, dato_ruc, tipo, regimen, codigo_aduana, anio,
                                 numero_declaracion, len_dua, dato_fecha_num, datos_tributos, datos_tributos_2,
                                 lista_partidas_arancelarias, declaracion_dua, concatenado, lista_descripcion_pa)
                    iter_fila_hoja_2 = escribir_datos_excel(hoja_1, hoja_2, fila_hoja_1, fila_hoja_2, tupla_dua)

                    print(f"DUA Fila {indice}: Datos extraídos y escritos en Excel correctamente.")
                    indice = indice + 1
                    fila_hoja_1 = fila_hoja_1 + 1
                    fila_hoja_2 = fila_hoja_2 + iter_fila_hoja_2
                    break

                elif error == 1:

                    if intentos < 3:
                        intentos += 1
                        driver.quit()
                        time.sleep(2)
                        driver = inicializar_driver(driver_path)
                        driver.get("https://ww3.sunat.gob.pe/aduanas/informli/ildua.htm")
                    else:
                        driver.quit()
                        time.sleep(2)
                        print(f"-> Se guardan los cambios registrados hasta la Fila {indice-1}.")
                        nombre_temp = f"Temp_DUA_Fila_{indice-1}.xlsx"
                        libro, hoja_1, hoja_2 = guardado_parcial(output_dir, libro, nombre_temp)
                        driver = inicializar_driver(driver_path)
                        driver.get("https://ww3.sunat.gob.pe/aduanas/informli/ildua.htm")
                        break

    if driver:
        driver.quit()

    if len(lista_filas_errores) > 0:
        tupla_errores = tuple(lista_filas_errores)
        print("No se pudieron extraer los datos de las consultas DUA de las siguientes filas:")
        print(tupla_errores)

    else:
        print("¡Se pudieron extraer los datos de todas las consultas DUA!")

    # Guardar el archivo Excel final
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("GUARDADO DEL ARCHIVO EXCEL FINAL\n")

    while True:
        try:
            nombre_excel = dato_razon_social + " - Consultas DUA.xlsx"
            excel_final_path = os.path.join(output_dir, nombre_excel)
            libro.save(excel_final_path)
            print("Extracción de datos de las consultas de DUA finalizada con éxito.")
            print(f"Archivo '{nombre_excel}' guardado en la ruta '{output_dir}'")
            messagebox.showinfo(
                title = "DUA_QueryExtractor",
                message = f"Archivo '{nombre_excel}' guardado en la ruta '{output_dir}'")
            break

        except:
            print("El archivo Excel se encuentra abierto.")
            entrada = input("Cierre el archivo, y presione Enter. Escriba 'salir' para cerrar el programa: ")
            if entrada.lower() == 'salir':
                break

# --- GUI ---
class DUAExtractorGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DUA QueryExtractor")
        self.geometry("500x500")
        #self.resizable(False, False)

        # Variables para rutas
        self.excel_path = None
        self.txt_path = None
        self.driver_path = None
        self.output_dir = None

        # Widgets
        self.create_widgets()
        self.update_start_button()

    def create_widgets(self):
        pad = {'padx': 10, 'pady': 5}

        # Botón Excel
        tk.Button(self, text="Seleccionar plantilla Excel", command=self.select_excel).pack(**pad)
        self.lbl_excel = tk.Label(self, text="No seleccionado")
        self.lbl_excel.pack(**pad)

        # Botón TXT
        tk.Button(self, text="Seleccionar archivo TXT", command=self.select_txt).pack(**pad)
        self.lbl_txt = tk.Label(self, text="No seleccionado")
        self.lbl_txt.pack(**pad)

        # Botón Driver
        tk.Button(self, text="Seleccionar EdgeDriver (ZIP/EXE)", command=self.select_driver).pack(**pad)
        self.lbl_driver = tk.Label(self, text="No seleccionado")
        self.lbl_driver.pack(**pad)

        # Botón Carpeta salida
        tk.Button(self, text="Seleccionar carpeta salida", command=self.select_output_dir).pack(**pad)
        self.lbl_output = tk.Label(self, text="No seleccionado")
        self.lbl_output.pack(**pad)

        # Progressbar
        from tkinter import ttk
        self.progress = ttk.Progressbar(self, orient='horizontal', length=400, mode='determinate')
        self.progress.pack(pady=10)
        self.progress_label = tk.Label(self, text="Progreso: 0/0")
        self.progress_label.pack()

        # Botón inicio
        self.btn_start = tk.Button(self, text="Iniciar extracción", command=self.start_process, state=tk.DISABLED)
        self.btn_start.pack(pady=20)

    def select_excel(self):
        path = askopenfilename(title="Seleccione la plantilla Excel", filetypes=[("Excel files","*.xlsx;*.xls")])
        if path:
            self.excel_path = path
            self.lbl_excel.config(text=os.path.basename(path))
        self.update_start_button()

    def select_txt(self):
        path = askopenfilename(title="Seleccione archivo TXT", filetypes=[("TXT files","*.txt")])
        if path:
            self.txt_path = path
            self.lbl_txt.config(text=os.path.basename(path))
        self.update_start_button()

    def select_driver(self):
        path = askopenfilename(title="Seleccione EdgeDriver ZIP o EXE", filetypes=[("ZIP/EXE files","*.zip;*.exe")])
        if path:
            # Si es zip, extraer
            if path.lower().endswith('.zip'):
                dest = Path('edgedriver_win64')
                dest.mkdir(exist_ok=True)
                with zipfile.ZipFile(path, 'r') as zip_ref:
                    zip_ref.extractall(dest)
                driver_exe = dest / 'msedgedriver.exe'
                self.driver_path = str(driver_exe)
            else:
                self.driver_path = path
            self.lbl_driver.config(text=os.path.basename(path))
        self.update_start_button()

    def select_output_dir(self):
        path = askdirectory(title="Seleccione carpeta donde guardar resultados")
        if path:
            self.output_dir = path
            self.lbl_output.config(text=path)
        self.update_start_button()

    def update_start_button(self):
        if all([self.excel_path, self.txt_path, self.driver_path, self.output_dir]):
            self.btn_start.config(state=tk.NORMAL)
        else:
            self.btn_start.config(state=tk.DISABLED)

    def start_process(self):
        # Ejecutar en hilo para no congelar GUI
        thread = threading.Thread(
            target=main_process,
            args=(self.excel_path, self.txt_path, self.driver_path, self.output_dir, self.progress, self.progress_label),
            daemon=True
        )
        thread.start()
        self.btn_start.config(state=tk.DISABLED)

if __name__ == "__main__":

    # main()
    # time.sleep(2)
    # print("\nProceso finalizado. Puede cerrar el programa.\n")
    # time.sleep(3)
    imprimir_presentacion()
    time.sleep(2)
    print("INICIANDO APLICACIÓN...")
    time.sleep(2)
    app = DUAExtractorGUI()
    app.mainloop()