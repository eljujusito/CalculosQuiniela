#Descarga los porcentajes jugados según ONLAE de la web de EduardoLosilla una vez comenzada la jornada actual
from bs4 import BeautifulSoup
from selenium import webdriver
import time, openpyxl, getpass
from openpyxl import load_workbook
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from bs4 import BeautifulSoup
from datetime import datetime

Usuario= getpass.getuser()
RutaExcel='C:/Users/'+Usuario+'/Dropbox/XLS/CDQ/QuiniLab2.xlsx'
LibroExcel = load_workbook(RutaExcel)
HojaExcel = LibroExcel['ONLAE']
options = webdriver.ChromeOptions()
options.add_argument('--ignore-certificate-errors')
#options.add_argument('--incognito')
options.add_argument("--disable-search-engine-choice-screen")
#options.add_argument('--headless')
driver = webdriver.Chrome(options=options)
Pagina='https://www.eduardolosilla.es/'
driver.get(Pagina)
#/html/body/app-root/app-home-quiniela/div/div[1]/div[1]/div/app-boleto-multiples-quiniela/div/app-boleto-container/div/div/div[1]/div[3]/div[3]/div[1]/app-boleto-multiples-caja-base-header/div/div/app-selector/div/select
#/html/body/app-root/app-home-quiniela/div/div[3]/div/app-escrutinios-lateral/div[1]/div[2]/div[1]/ngu-carousel/div[1]/div/div[1]/ngu-item[1]/div/div[1]/app-selector/div/select
#'/html/body/app-root/app-home-quiniela/div/div[3]/*[@id="u-hidden-scrollbar"]'
time.sleep(4)
driver.find_element(By.CLASS_NAME,'c-aviso-cookies__btn').click()
xpath = '/html/body/app-root/app-home-quiniela/div/div[3]/div/app-escrutinios-lateral/div[1]/div[2]/div[1]/ngu-carousel/div[1]/div/div[1]/ngu-item[1]/div/div[1]/app-selector/div/select'
driver.find_element(By.XPATH,xpath).click()
time.sleep(1)
driver.find_element(By.XPATH,xpath).send_keys(Keys.DOWN)
driver.find_element(By.XPATH,xpath).send_keys(Keys.DOWN)
driver.find_element(By.XPATH,xpath).send_keys(Keys.RETURN)
time.sleep(1)
Sopa=BeautifulSoup(driver.page_source, 'html.parser')
Ternas=Sopa.find_all('div',{'class':'c-caja_base__partido__fila_partido__fila_botones u-clearfix ng-star-inserted m-tipo-porcentaje'})
linea=2
for Terna in Ternas:
    elementos = Terna.text.split('\n')
    elementos_filtrados = [elem for elem in elementos if elem]
    HojaExcel.cell(linea,9).value=Jugaron1=int(elementos_filtrados[0].strip())
    HojaExcel.cell(linea,10).value=JugaronX=int(elementos_filtrados[2].strip())                                 
    HojaExcel.cell(linea,11).value=Jugaron2=int(elementos_filtrados[4].strip()) 
    print(f"{Jugaron1}, {JugaronX},{Jugaron2}")                                
    linea+=1
HojaExcel.cell(16, 12).value=datetime.now().strftime("%d/%m/%y %H:%M:%S")

LibroExcel.save(RutaExcel)  
driver.quit()
