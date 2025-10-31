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

def extraer_tc_sunat(driver):

    url = "https://e-consulta.sunat.gob.pe/cl-at-ittipcam/tcS01Alias"
    driver.get(url)

    print("\nCargando la página del tipo de cambio - SUNAT.")
    time.sleep(2)
    print("En dicha página, seleccione el mes que desee extraer los datos del tipo de cambio.")
    time.sleep(1)
    entrada = input("Presione ENTER para capturar los datos. Escriba 'salir' para cerrar el programa: ")

    if entrada.lower() != 'salir':
        time.sleep(1)
        print("¡Datos extraídos correctamente!")

        html_tc_sunat = driver.page_source
        soup_tc_sunat = BeautifulSoup(html_tc_sunat, 'html.parser')
    
    else:
        html_tc_sunat = None
        soup_tc_sunat = None

    return (html_tc_sunat, soup_tc_sunat, entrada)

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

def obtener_listaFechas_tc_sunat(html_tc_sunat, soup_tc_sunat):

    # Creación de las listas de los días por cada mes

    diasMes_28 = []

    for diaMes_28 in range(1, 29):
        diasMes_28.append(diaMes_28)

    diasMes_29 = diasMes_28.copy()
    diasMes_29.append(29)

    diasMes_30 = diasMes_29.copy()
    diasMes_30.append(30)

    diasMes_31 = diasMes_30.copy()
    diasMes_31.append(31)

    meses_con_30d = ['4', '6', '9', '11']
    meses_con_31d = ['1', '3', '5', '7', '8', '10', '12']
    primeros_dias_meses = ['1', '2', '3', '4', '5', '6', '7', '8', '9']

    tc_compra = []
    tc_venta = []
    lista_fecha_tc = []

    # Ejemplo: Extraer datos de un elemento con un ID específico
    div_calendario = soup_tc_sunat.find(id='holder-calendar')

    # Ejemplo: Extraer datos de un elemento con una clase específica
    clase_tabla = div_calendario.find('table', class_='calendar-table table table-condensed')
    #print(clase_tabla)

    # Encontrar mes y año

    indice_texto = html_tc_sunat.find('table-bordered calendar-day current')
    texto_mes_anio = html_tc_sunat[indice_texto:indice_texto+46]
    #print(texto_mes_anio)

    indice_anio = texto_mes_anio.find('_')
    anio_html = texto_mes_anio[indice_anio+1 : indice_anio+5]
    #print(anio_html)

    indice_mes = texto_mes_anio.find('_', indice_anio+1)
    mes_html = texto_mes_anio[indice_mes+1 : indice_mes+3]
    if '_' in mes_html:
        mes_html = mes_html[0]
    #print(mes_html)

    # Ejemplo: Extraer datos de una división específica (tag <div>)

    if mes_html in meses_con_30d:
        diasAnalizar = diasMes_30.copy()

    elif mes_html in meses_con_31d:
        diasAnalizar = diasMes_31.copy()

    else:
        AnioBisiesto = esAnioBisiesto(anio_html)

        if AnioBisiesto == 1:
            diasAnalizar = diasMes_29.copy()
        else:
            diasAnalizar = diasMes_28.copy()

    for dia_mes in diasAnalizar:

        dia_mes = str(dia_mes)

        etiqueta_td = 'table-bordered calendar-day current _' + anio_html + '_' + mes_html + '_' + dia_mes + ' js-cal-option'
        #print(etiqueta_td)

        td = clase_tabla.find('td', class_= etiqueta_td)
        #print(td)

        if td is None:
            etiqueta_td = 'table-bordered calendar-day current _' + anio_html + '_' + mes_html + '_' + dia_mes + ' selected js-cal-option'
            td = clase_tabla.find('td', class_= etiqueta_td)
            #print(td)

        if td is None:
            etiqueta_td = 'table-bordered calendar-day current _' + anio_html + '_' + mes_html + '_' + dia_mes + ' c-saturday js-cal-option'
            td = clase_tabla.find('td', class_= etiqueta_td)
            #print(td)

        if td is None:
            etiqueta_td = 'table-bordered calendar-day current _' + anio_html + '_' + mes_html + '_' + dia_mes + ' selected c-saturday js-cal-option'
            td = clase_tabla.find('td', class_= etiqueta_td)
            #print(td)

        if td is None:
            etiqueta_td = 'table-bordered calendar-day current _' + anio_html + '_' + mes_html + '_' + dia_mes + ' c-sunday js-cal-option'
            td = clase_tabla.find('td', class_= etiqueta_td)
            #print(td)

        if td is None:
            etiqueta_td = 'table-bordered calendar-day current _' + anio_html + '_' + mes_html + '_' + dia_mes + ' selected c-sunday js-cal-option'
            td = clase_tabla.find('td', class_= etiqueta_td)
            #print(td)

        if td:

            divs_compra = td.find_all('div', class_='event normal-all-day begin end')
            for div in divs_compra:
                if 'Compra' in div.get_text():
                    valor_compra = div.get_text().split()[-1]  # Extraer el último elemento que es el valor
                    tc_compra.append(valor_compra)

            divs_venta = td.find_all('div', class_='event pap-all-day begin end')
            for div in divs_venta:
                if 'Venta' in div.get_text():
                    valor_venta = div.get_text().split()[-1]  # Extraer el último elemento que es el valor
                    tc_venta.append(valor_venta)

            if dia_mes in primeros_dias_meses:
                dia_fecha_tc = '0' + dia_mes

            else:
                dia_fecha_tc = dia_mes

            if mes_html in primeros_dias_meses:
                mes_fecha_tc = '0' + mes_html

            else:
                mes_fecha_tc = mes_html

            fecha_tc = dia_fecha_tc + '/' + mes_fecha_tc + '/' + anio_html + '|' + valor_compra + '|' + valor_venta
            lista_fecha_tc.append(fecha_tc)

    return (mes_fecha_tc, anio_html, lista_fecha_tc)

def determinar_mes(mes_str):

    if mes_str == '01':
        mes = 'Enero'
    elif mes_str == '02':
        mes = 'Febrero'
    elif mes_str == '03':
        mes = 'Marzo'
    elif mes_str == '04':
        mes = 'Abril'
    elif mes_str == '05':
        mes = 'Mayo'
    elif mes_str == '06':
        mes = 'Junio'
    elif mes_str == '07':
        mes = 'Julio'
    elif mes_str == '08':
        mes = 'Agosto'
    elif mes_str == '09':
        mes = 'Setiembre'
    elif mes_str == '10':
        mes = 'Octubre'
    elif mes_str == '11':
        mes = 'Noviembre'
    elif mes_str == '12':
        mes = 'Diciembre'

    return mes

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
                print("\n¡Genial! El controlador de Edge pudo cargar con éxito la página de Google.")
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
    nombre_txt = os.path.basename(txt_path)

    while True:

        listaFechas_tc_sunat = []

        (html_tc_sunat, soup_tc_sunat, entrada) = extraer_tc_sunat(driver)

        if entrada.lower() != 'salir':
            (mes_fecha_tc, anio_html, listaFechas_tc_sunat) = obtener_listaFechas_tc_sunat(html_tc_sunat, soup_tc_sunat)
            mes = determinar_mes(mes_fecha_tc)
            with open(txt_path, 'a') as archivo:
                for elemento in listaFechas_tc_sunat:
                    archivo.write("\n" + elemento)
            time.sleep(1)
            print(f"Los datos del tipo de cambio para el mes de {mes} {anio_html} han sido escritos con éxito en el archivo '{nombre_txt}'.")

        else:
            print("\nCerrando el navegador automatizado de Edge.")
            driver.quit()
            break

if __name__ == "__main__":
    main()
    time.sleep(2)
    print("\nProceso finalizado. Puede cerrar el programa.\n")
    time.sleep(2)