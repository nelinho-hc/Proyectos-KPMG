from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from bs4 import BeautifulSoup
from tkinter.filedialog import askdirectory, askopenfilename
from tkinter import messagebox
from pathlib import Path
import openpyxl
import urllib.request, urllib.parse, urllib.error
import tkinter as tk
import time
import os
import shutil
import zipfile

def imprimir_presentacion():

    print("KPMG")
    print("TAX COMPLIANCE")
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("¡Bienvenidos a RUC_DataExtractor!")
    time.sleep(1)
    print("Esta aplicación ha sido elaborada con el objetivo de automatizar la extracción de datos de un listado de RUCs.")
    print("Por favor, siga las indicaciones del manual 'Instructivo de uso de la herramienta RUC_DataExtractor'.")
    print("Para cualquier consulta, contactarse con el área de TAX LAB.")
    print("Elaborado por Nelinho Hurtado.")
    time.sleep(2)
    print("----------------------------------------------------------------------------------------------------------------------")

def imprimir_indicaciones():

    print("INDICACIONES:")
    time.sleep(1)
    print("La aplicación requerirá que se ejecuten ventanas automatizadas del navegador Microsoft Edge en segundo plano.")
    print("Por favor, no las cierre ni minimice hasta que finalice el proceso de extracción de datos. Puede continuar con sus")
    print("labores y seguir navegando a través de otra ventana de Edge mientras el programa sigue ejecutándose.")
    time.sleep(2)
    print("----------------------------------------------------------------------------------------------------------------------")

def inicializar_driver(driver_path, carpeta_descargas):

    edge_options = Options()
    preferencias = {
        "download.default_directory": carpeta_descargas
    }
    edge_options.add_argument('--ignore-certificate-errors')
    #edge_options.add_argument('--headless')  # Ejecutar en modo headless (sin interfaz gráfica)
    edge_options.add_argument('--no-sandbox')
    edge_options.add_argument('--disable-dev-shm-usage')
    edge_options.use_chromium = True
    edge_options.add_experimental_option("prefs", preferencias)
    service = EdgeService(driver_path)
    driver = webdriver.Edge(service = service, options = edge_options)

    return driver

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

def consultar_ruc(driver, ruc):

    # Cargar la página de la consulta de RUC
    url = "https://e-consultaruc.sunat.gob.pe/cl-ti-itmrconsruc/FrameCriterioBusquedaWeb.jsp"
    driver.get(url)

    # Ingresar el número de RUC
    time.sleep(0.5)
    ruc_input = driver.find_element(By.ID, 'txtRuc')
    ruc_input.clear()
    ruc_input.send_keys(ruc)

    # Clic en el botón "Buscar"
    time.sleep(0.1)
    boton_buscar = driver.find_element(By.ID, 'btnAceptar')
    boton_buscar.click()

    # Espera un momento para que la siguiente página cargue
    time.sleep(1)

    try:
        # Verificar si aparece la alerta de RUC inválido
        alerta = driver.switch_to.alert
        alerta.accept()
        time.sleep(0.1)
        soup = None

    except:
        # Obtener el contenido HTML
        html_temp = driver.page_source

        # Formatear el HTML usando BeautifulSoup
        soup = BeautifulSoup(html_temp, 'html.parser')

    return soup

def consultar_multiples_ruc_10(driver, lista_ruc):

    # Cargar la página de la consulta de RUC
    url = "https://e-consultaruc.sunat.gob.pe/cl-ti-itmrconsmulruc/jrmS00Alias"
    driver.get(url)
    time.sleep(0.5)

    for ruc in lista_ruc:

        # Ingresar el número de RUC
        time.sleep(0.1)
        ruc_input = driver.find_element(By.ID, 'txtRuc')
        ruc_input.clear()
        ruc_input.send_keys(ruc)

        # Clic en el botón "Añadir"
        time.sleep(0.1)
        boton_anadir = driver.find_element(By.XPATH, '//button[@onclick="agregarRuc()"]')
        boton_anadir.click()

    # Espera un momento para enviar los datos de RUC
    time.sleep(0.5)
    boton_enviar = driver.find_element(By.XPATH, '//button[@onclick="enviarListaRuc2()"]')
    boton_enviar.click()

    # Espera un momento para descargar los datos de RUC
    time.sleep(1)
    enlace_descarga = driver.find_element(By.XPATH, '//a[contains(@href, "descargaArchivoAlias")]')
    enlace_descarga.click()

def consultar_multiples_ruc_100(driver, ruta_txt):

    error = None

    # Cargar la página de la consulta de RUC
    url = "https://e-consultaruc.sunat.gob.pe/cl-ti-itmrconsmulruc/jrmS00Alias"
    driver.get(url)
    time.sleep(0.5)

    # Elegir la opción de cargar archivos TXT (100 RUC)
    seccion_archivo = driver.find_element(By.XPATH, '//a[@onclick="ActivarPerJur()"]')
    seccion_archivo.click()

    # Cargar archivo TXT
    time.sleep(1)
    cargar_txt = driver.find_element(By.ID, 'txtfile')
    cargar_txt.send_keys(ruta_txt)

    # Espera un momento para enviar el archivo TXT
    time.sleep(1)
    boton_enviar = driver.find_element(By.XPATH, '//button[@onclick="enviarArchivo2()"]')
    boton_enviar.click()

    # Espera un momento para descargar los datos de RUC
    time.sleep(2)
    enlace_descarga = driver.find_element(By.XPATH, '//a[contains(@href, "descargaArchivoAlias")]')
    enlace_descarga.click()

    error = 0

    return error

def agrupar_txt(ruta_txt, carpeta_txt_ruc):

    contador_archivo = 1

    with open(ruta_txt, 'r') as archivo:
        
        lineas = []

        for i, linea in enumerate(archivo, 1):

            lineas.append(linea)

            if i % 100 == 0:
                ruta_nuevo_archivo = f"{carpeta_txt_ruc}/Lista_RUC_{contador_archivo}.txt"

                with open(ruta_nuevo_archivo, 'w') as nuevo_archivo:
                    nuevo_archivo.writelines(lineas)

                lineas = []
                contador_archivo = contador_archivo + 1

        if lineas:
            ruta_nuevo_archivo = f"{carpeta_txt_ruc}/Lista_RUC_{contador_archivo}.txt"

            with open(ruta_nuevo_archivo, 'w') as nuevo_archivo:
                nuevo_archivo.writelines(lineas)

def descomprimir_txt(ruta_carpeta):

    indice = 1

    for archivo in os.listdir(ruta_carpeta):
        if archivo.endswith('.zip'):
            ruta_archivo = os.path.join(ruta_carpeta, archivo)

            # Extraer el contenido del archivo zip
            with zipfile.ZipFile(ruta_archivo, 'r') as zip_ref:
                zip_ref.extractall(ruta_carpeta)

                # Renombrar los archivos extraídos
                for archivo_extraido in zip_ref.namelist():
                    nuevo_nombre = f"Datos_RUC_{indice}.txt"
                    ruta_extraida = os.path.join(ruta_carpeta, archivo_extraido)
                    nueva_ruta = os.path.join(ruta_carpeta, nuevo_nombre)

                    # Renombrar el archivo extraído
                    os.rename(ruta_extraida, nueva_ruta)

                    indice = indice + 1

            # Borrar el archivo zip
            os.remove(ruta_archivo)

        else:
            ruta_archivo = os.path.join(ruta_carpeta, archivo)
            os.remove(ruta_archivo)

def obtener_celda(columna, fila):

    celda = columna + str(fila)

    return celda

def seleccionar_plantilla_excel():

    print("Seleccione la plantilla en Excel para iniciar la extracción de datos de las consultas RUC.")

    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    excel_plantilla_path =  askopenfilename(
        title = "Seleccione la plantilla en Excel para iniciar la extracción de datos de las consultas RUC",
        filetypes = (("Archivos de Excel", "*.xlsx;*.xls"), ("Todos los archivos", "*.*"))
    )

    return excel_plantilla_path

def seleccionar_txt():

    print("Seleccione el documento de texto que contiene el listado de RUCs.")
    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    txt_path = askopenfilename(
        title = "Seleccione el documento de texto que contiene el listado de RUCs",
        filetypes = (("Archivos TXT", "*.txt"), ("Todos los archivos", "*.*"))
    )

    return txt_path

def seleccionar_carpeta_final():

    print("Seleccione la carpeta donde desee guardar el archivo Excel.")
    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    carpeta_final_path =  askdirectory(title = "Seleccione la carpeta donde desee guardar el archivo Excel")

    return carpeta_final_path

def main():

    # Carpeta de RUC Agrupados

    if not os.path.isdir('Temp_Lista_RUC_Agrupados'):
        os.mkdir('Temp_Lista_RUC_Agrupados')
        carpeta_ruc_agrupados = os.path.abspath('Temp_Lista_RUC_Agrupados')
    
    else:
        for archivo in os.listdir('Temp_Lista_RUC_Agrupados'):
            ruta_archivo = os.path.join('Temp_Lista_RUC_Agrupados', archivo)
            if os.path.isfile(ruta_archivo) or os.path.islink(ruta_archivo):
                os.unlink(ruta_archivo)
        carpeta_ruc_agrupados = os.path.abspath('Temp_Lista_RUC_Agrupados')

    # Carpeta de Descargas ZIP

    if not os.path.isdir('Temp_Descargas_Datos_RUC'):
        os.mkdir('Temp_Descargas_Datos_RUC')
        carpeta_descargas = os.path.abspath('Temp_Descargas_Datos_RUC')
    
    else:
        for archivo in os.listdir('Temp_Descargas_Datos_RUC'):
            ruta_archivo = os.path.join('Temp_Descargas_Datos_RUC', archivo)
            if os.path.isfile(ruta_archivo) or os.path.islink(ruta_archivo):
                os.unlink(ruta_archivo)
        carpeta_descargas = os.path.abspath('Temp_Descargas_Datos_RUC')

    imprimir_presentacion()
    time.sleep(2)
    imprimir_indicaciones()
    time.sleep(5)
    print("SELECCIÓN DE PLANTILLA EXCEL, ARCHIVO TXT CON EL LISTADO DE RUCs Y CARPETA DONDE SERÁ GUARDADO EL ARCHIVO RESULTANTE\n")
    time.sleep(1)
    # Selección de plantilla, archivo TXT y carpeta final

    plantilla_path = seleccionar_plantilla_excel()

    if not plantilla_path:
        print('No se seleccionó ninguna plantilla de Excel. La aplicación se detendrá.')
        return
    else:
        print("Plantilla de Consultas RUC seleccionada correctamente.")

    time.sleep(1)

    txt_path = seleccionar_txt()

    if not txt_path:
        print('No se seleccionó ningún archivo TXT. La aplicación se detendrá.')
        return
    else:
        print(f"Archivo '{os.path.basename(txt_path)}' cargado correctamente.")

    time.sleep(1)

    carpeta_final_path = seleccionar_carpeta_final()

    if not carpeta_final_path:
        print('No se seleccionó ninguna carpeta. La aplicación se detendrá.')
        return
    else:
        print("Carpeta seleccionada correctamente.")

    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("VERIFICACIÓN DE EXISTENCIA DE LA CARPETA 'EDGEDRIVER_WIN64'\n")
    time.sleep(1)
    print("Se verificará si existe la carpeta 'edgedriver_win64' en la carpeta de trabajo, la cual contiene al controlador")
    print("de Edge necesario para navegar en internet de manera completamente automática.\n")
    esCarpetaDriverCreada = verificar_carpeta_driver()
    time.sleep(1)
    
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("VERIFICACIÓN DE LA VERSIÓN DEL CONTROLADOR 'EDGEDRIVER'\n")
    time.sleep(1)
    print("Se probará cargando la página web de Google. Por favor, no presione el botón de minimizar o cerrar.")
    time.sleep(2)
    print("Si tiene éxito, se iniciará con el proceso de consultas múltiples de RUC.")
    print("Caso contrario, deberá seguir los pasos para actualizar a la última versión del controlador Edge.")
    time.sleep(2)
    nombre_carpeta_driver = 'edgedriver_win64'
    driver_path = nombre_carpeta_driver + "/msedgedriver.exe"

    while True:

        try:
            driver = inicializar_driver(driver_path, carpeta_descargas)
            driver.get("https://www.google.com")

            if driver:
                print("\n¡Genial! El controlador de Edge pudo cargar con éxito la página web de Google.")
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
    print("INICIO DEL PROCESO DE EXTRACCIÓN DE DATOS DEL LISTADO DE RUCs\n")

    # Inicializar Excel
    libro = openpyxl.load_workbook(plantilla_path)
    hoja_1 = libro['Sheet1']

    # Establecer los parámetros para la escritura de los datos extraídos
    fila_inicial = 8
    columna_inicio = 2      # Columna B
    cuenta = 1

    # Leer el archivo TXT con el listado de RUCs

    # with open(txt_path, 'r', encoding='utf-8') as archivo_txt:
    #     lineas_ruc = archivo_txt.readlines()

    # lineas_ruc = [linea.strip() for linea in lineas_ruc]
    # cantidad_agrupar = 10
    # grupos_ruc = [lineas_ruc[i:i + cantidad_agrupar] for i in range(0, len(lineas_ruc), cantidad_agrupar)]

    # for grupo_ruc in grupos_ruc:
    #     consultar_multiples_ruc_10(driver, grupo_ruc)
    #     time.sleep(1)

    # Se obtiene la cantidad de líneas del listado de RUCs
    with open(txt_path, 'r') as archivo:
        cantidad_ruc = len(archivo.readlines())

    # Se crean archivos TXT nuevos por cada 100 líneas
    agrupar_txt(txt_path, carpeta_ruc_agrupados)
    print("Se crearon nuevo archivos TXT agrupados de 100 en 100 en la carpeta 'Temp_Lista_RUC_Agrupados'.\n")

    # Se cargan los nuevos archivos TXT al portal de la SUNAT
    for archivo_txt in os.listdir(carpeta_ruc_agrupados):

        ruta_txt = os.path.join(carpeta_ruc_agrupados, archivo_txt)
        error = None

        while True:
            try:
                error = consultar_multiples_ruc_100(driver, ruta_txt)
                time.sleep(0.5)
            except:
                error = 1
                print(f"-> Error al descargar el archivo {cuenta} del portal de la SUNAT.")
                print("-> Problemas al minimizar la ventana de Edge automatizado. Se cerrará la ventana actual y se abrirá una nueva.")
            finally:
                if error == 0:
                    print(f"\n-> Descarga correcta del archivo {cuenta}.\n")
                    cuenta = cuenta + 1
                    break
                elif error == 1:
                    driver.quit()
                    time.sleep(2)
                    driver = inicializar_driver(driver_path, carpeta_descargas)
                    driver.get("https://e-consultaruc.sunat.gob.pe/cl-ti-itmrconsmulruc/jrmS00Alias")

    time.sleep(4)
    print("\nSe descargaron los datos de todo el listado RUC en la carpeta 'Temp_Descargas_Datos_RUC'.")

    # Se descomprimen los archivos ZIP para obtener los TXT
    descomprimir_txt(carpeta_descargas)
    print('Los archivos TXT descomprimidos están listos para ser cargados a Excel.')

    # Se escriben los datos de todos los TXT al archivo Excel cargado
    for archivo in os.listdir(carpeta_descargas):
        if archivo.endswith('.txt'):
            ruta_archivo = os.path.join(carpeta_descargas, archivo)

            # Leer el archivo TXT línea por línea
            with open(ruta_archivo, 'r', encoding='utf-8') as txt:
                lineas = txt.readlines()[1:]

                # Escribir los datos en Excel
                for fila_num, linea in enumerate(lineas, start=fila_inicial):
                    # Separar los datos por el limitador "|"
                    datos = linea.strip().split("|")

                    # Comprobar si la línea contiene datos
                    if any(dato.strip() for dato in datos):
                        for col_num, dato in enumerate(datos, start=columna_inicio):
                            hoja_1.cell(row=fila_num, column=col_num, value=dato.strip())
                        
                        fila_num = fila_num + 1

                fila_inicial = fila_num
                
    if driver:
        driver.quit()

    # Guardar el archivo Excel final
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("GUARDADO DEL ARCHIVO EXCEL FINAL\n")

    while True:
        try:
            nombre_excel = f"Consultas RUC_Total_{cantidad_ruc}.xlsx"
            excel_final_path = os.path.join(carpeta_final_path, nombre_excel)
            libro.save(excel_final_path)
            print("Datos de las consultas RUC escritos en Excel con éxito")
            print(f"Archivo '{nombre_excel}' guardado en la ruta '{carpeta_final_path}'")
            messagebox.showinfo(
                title = "RUC_DataExtractor",
                message = f"Archivo '{nombre_excel}' guardado en la ruta '{carpeta_final_path}'")
            break

        except:
            print("El archivo Excel se encuentra abierto.")
            entrada = input("Cierre el archivo, y presione Enter. Escriba 'salir' para cerrar el programa: ")
            if entrada.lower() == 'salir':
                break

if __name__ == "__main__":
    main()
    time.sleep(2)
    print("\nProceso finalizado. Puede cerrar el programa.\n")
    time.sleep(2)