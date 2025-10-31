from selenium import webdriver
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from bs4 import BeautifulSoup
import urllib.request, urllib.parse, urllib.error
import tkinter as tk
from tkinter.filedialog import askdirectory, askopenfilename
import time
import os
import shutil
from pathlib import Path
import zipfile

def imprimir_presentacion():

    print("KPMG")
    print("TAX COMPLIANCE")
    time.sleep(1)
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("¡Bienvenidos a ExchangeBot!")
    time.sleep(1)
    print("Esta aplicación ha sido elaborada con el objetivo de automatizar la extracción de datos del tipo de cambio.")
    print("Por favor, siga las indicaciones del manual 'Instructivo de uso de la herramienta ExchangeBot'.")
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

def extraer_tc_sbs(driver):

    url = "https://www.sbs.gob.pe/app/stats/TC-CV-Historico.asp"
    driver.get(url)

    print("\nCargando la página del tipo de cambio - SBS.")
    time.sleep(2)
    print("En dicha página, seleccione el rango de fechas y la moneda que desee extraer los datos del tipo de cambio.")
    time.sleep(1)
    entrada = input("Presione ENTER para capturar los datos. Escriba 'salir' para cerrar el programa: ")

    if entrada.lower() != 'salir':
        time.sleep(1)
        print("¡Datos extraídos correctamente!")

        html_tc_sbs = driver.page_source
        soup_tc_sbs = BeautifulSoup(html_tc_sbs, 'html.parser')
    
    else:
        soup_tc_sbs = None

    return (soup_tc_sbs, entrada)

def seleccionar_txt():

    print("Seleccione el documento de texto en el que desee escribir los datos del tipo de cambio.")
    raiz = tk.Tk()
    raiz.withdraw()
    time.sleep(1)

    txt_path = askopenfilename(
        title = "Seleccione el documento de texto en el que desee escribir los datos del tipo de cambio",
        filetypes = (("Archivos TXT", "*.txt"), ("Todos los archivos", "*.*"))
    )

    return txt_path

def esAnioBisiesto(anio):

    anio = int(anio)

    if anio % 4 == 0:
        if anio % 100 == 0:
            if anio % 400 == 0:
                anioBisiesto = 1
            else:
                anioBisiesto = 0
        else:
            anioBisiesto = 1
    else:
        anioBisiesto = 0

    return anioBisiesto

def obtener_dias_restantes(fecha_sbs):

    lista_dias_restantes = []

    dia = int(fecha_sbs.split('/')[0])
    mes = fecha_sbs.split('/')[1]
    anio = fecha_sbs.split('/')[2][0:4]
    
    meses_con_30d = ['04', '06', '09', '11']
    meses_con_31d = ['01', '03', '05', '07', '08', '10', '12']

    if mes in meses_con_30d:
        while dia < 30:
            dia = dia + 1
            lista_dias_restantes.append(dia)

    elif mes in meses_con_31d:
        while dia < 31:
            dia = dia + 1
            lista_dias_restantes.append(dia)
    else:
        AnioBisiesto = esAnioBisiesto(anio)

        if AnioBisiesto == 1:
            while dia < 29:
                dia = dia + 1
                lista_dias_restantes.append(dia)
        else:
            while dia < 28:
                dia = dia + 1
                lista_dias_restantes.append(dia)

    return lista_dias_restantes

def main():

    imprimir_presentacion()
    time.sleep(2)
    imprimir_indicaciones()
    time.sleep(5)
    print("SELECCIÓN DEL ARCHIVO TXT A ESCRIBIR")
    time.sleep(1)
    txt_path = seleccionar_txt()

    if not txt_path:
        print('No se seleccionó ningún archivo TXT. La aplicación se detendrá.')
        return
    else:
        print("Archivo TXT cargado correctamente.")

    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("VERIFICACIÓN DE EXISTENCIA DE LA CARPETA 'EDGEDRIVER_WIN64'\n")
    time.sleep(1)
    print("Se verificará si existe la carpeta 'edgedriver_win64' en la carpeta de trabajo, la cual contiene al controlador")
    print("de Edge necesario para navegar en internet de manera completamente automática, y así consultar los tipos de cambio.\n")
    esCarpetaDriverCreada = verificar_carpeta_driver()
    time.sleep(1)
    
    print("----------------------------------------------------------------------------------------------------------------------")
    time.sleep(1)
    print("VERIFICACIÓN DE LA VERSIÓN DEL CONTROLADOR 'EDGEDRIVER'\n")
    time.sleep(1)
    print("Se probará cargando la página web de Google. Por favor, no presione el botón de minimizar o cerrar.")
    time.sleep(2)
    print("Si tiene éxito, se iniciará con el proceso de extracción de datos de los tipos de cambio.")
    print("Caso contrario, deberá seguir los pasos para actualizar a la última versión del controlador Edge.")
    time.sleep(2)
    nombre_carpeta_driver = 'edgedriver_win64'
    driver_path = nombre_carpeta_driver + "/msedgedriver.exe"

    while True:

        try:
            driver = inicializar_driver(driver_path)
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
    print("INICIO DEL PROCESO DE EXTRACCIÓN DE DATOS DE LOS TIPOS DE CAMBIO\n")

    (soup_tc_sbs, entrada) = extraer_tc_sbs(driver)

    if entrada.lower() != 'salir':

        lista_fechas_extraidas = soup_tc_sbs.find_all(class_ = 'APLI_fila3')
        lista_compra_venta_extraidas = soup_tc_sbs.find_all(class_ = 'APLI_fila2')

        listaFechas = []
        indice = 0

        for fecha in lista_fechas_extraidas:
            compra = lista_compra_venta_extraidas[indice].text.strip()
            venta = lista_compra_venta_extraidas[indice+1].text.strip()
            fecha_tc = fecha.text + '|' + compra + '|' + venta
            indice = indice + 2
            listaFechas.append(fecha_tc)

        listaFechas_tc_sbs = []
        indice = 0

        for fecha_sbs in listaFechas:

            if indice < len(listaFechas) - 1:

                dia_i0 = fecha_sbs.split('/')[0]
                dia_i1 = listaFechas[indice+1].split('/')[0]

                mes_i0 = fecha_sbs.split('/')[1]
                mes_i1 = listaFechas[indice+1].split('/')[1]

                difDias = int(dia_i1) - int(dia_i0)

                if difDias > 1:
                    difDias_temp = difDias - 1
                    listaFechas_tc_sbs.append(fecha_sbs)

                    while difDias_temp > 0:
                        diaNuevo = str(int(dia_i1) - difDias_temp)
                        if len(diaNuevo) == 1:
                            fechaNueva = '0' + diaNuevo + fecha_sbs[2:]
                        else:
                            fechaNueva = diaNuevo + fecha_sbs[2:]
                        listaFechas_tc_sbs.append(fechaNueva)
                        difDias_temp = difDias_temp - 1
                    
                elif difDias == 1:
                    listaFechas_tc_sbs.append(fecha_sbs)

                elif difDias < 0:
                    listaFechas_tc_sbs.append(fecha_sbs)
                    listaFechasRestantes = obtener_dias_restantes(fecha_sbs)

                    for fechaRestante in listaFechasRestantes:
                        fechaNuevaFinal = str(fechaRestante) + fecha_sbs[2:]
                        listaFechas_tc_sbs.append(fechaNuevaFinal)

                    if dia_i1 != '01':
                        
                        diaNuevoMes = int(dia_i1)
                        dia_temp = 1
                        while dia_temp < diaNuevoMes:
                            fechaNuevaInicio = '0' + str(dia_temp) + '/' + mes_i1 + fecha_sbs[5:]
                            listaFechas_tc_sbs.append(fechaNuevaInicio)
                            dia_temp = dia_temp + 1

            else:
                listaFechas_tc_sbs.append(fecha_sbs)

            indice = indice + 1

        with open(txt_path, 'a') as archivo:
            for elemento in listaFechas_tc_sbs:
                archivo.write("\n" + elemento)

        nombre_txt = os.path.basename(txt_path)
        print(f"Se escribieron los datos en el archivo '{nombre_txt}'.")

    else:
        print("\nCerrando el navegador automatizado de Edge.")
        driver.quit()
    
if __name__ == "__main__":
    main()
    time.sleep(2)
    print("\nProceso finalizado. Puede cerrar el programa.\n")
    time.sleep(2)