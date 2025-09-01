documentname='documento1'

import re
import time
import openpyxl
from colorama import Fore
from bs4 import BeautifulSoup
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.chrome.options import Options
import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import StaleElementReferenceException

from selenium.common.exceptions import ElementClickInterceptedException
from selenium.common.exceptions import NoSuchElementException

from selenium.webdriver.common.action_chains import ActionChains
import requests
import pdfplumber


options = Options()

options.add_argument('--disable-application-cache')
options.add_argument('--disable-blink-features=AutomationControlled')
options.add_argument("--disable-cookies")
options.add_argument("--disable-extensions")
options.add_argument('--no-sandbox')
options.add_argument("--disable-extensions")
options.add_argument("start-maximized")
options.add_argument('--disable-gpu')
options.add_argument("--disable-dev-shm-usage")
options.add_argument('--ignore-urlfetcher-cert-requests')
options.add_argument('--no-first-run')
options.add_argument("--disable-popup-blocking") 


driver = webdriver.Chrome(options=options)


driver.get("https://catalogo.consultaema.mx:75/busqueda-laboratorios-de-calibracion")


time.sleep(3)
showmorebutton = driver.find_element(By.XPATH, '//*[@id="app"]/div/div/div[2]/div[2]/div/div[4]/button')
showmorebutton.click()
time.sleep(1)


urlstoscrape=[]
acreditation = []
laboratoryname = []


decision_num=1
while decision_num==1:
    page=BeautifulSoup(driver.page_source, "html.parser")
    allrows=page.find_all("tr", class_="MuiTableRow-root MuiTableRow-hover")
    for row in allrows:
        name=row.find("span",class_='MuiButton-label').text.strip()
        prelab=row.find_all("td", class_="MuiTableCell-root MuiTableCell-body MuiTableCell-alignLeft")[1].text.strip()
        laboratoryname.append(prelab)
        urlstoscrape.append('https://catalogo.consultaema.mx:7070/acreditados/calibracion/Acreditados/'+name+'.pdf')
        acreditation.append(name)
        
    

    if len(driver.find_elements(By.XPATH, '//button[@title="Siguiente página" and contains(@class, "MuiButtonBase-root")]')) > 0:
        try:
            next_button = driver.find_element(By.XPATH, '//button[@title="Siguiente página" and contains(@class, "MuiButtonBase-root")]')
            next_button.click()
            time.sleep(2)
        except ElementClickInterceptedException:
            
            decision_num = 0


dataall=({
    'urlstoscrape': urlstoscrape,
    'Acreditacion': acreditation ,
    'Laboratory Name': laboratoryname  
})


dataall=pd.DataFrame(dataall).drop_duplicates()


dataall.reset_index(drop=True, inplace=True)


def pdfplumber_to_dataframe(url):
    
    response = requests.get(url)
    with open("temp.pdf", "wb") as f:
        f.write(response.content)

    columnas_deseadas = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII']
    all_tables = []

    with pdfplumber.open("temp.pdf") as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables()
            for table in tables:
                if len(table) > 1:
                    df = pd.DataFrame(table[1:], columns=table[0])
                    
                    columnas_presentes = [col for col in columnas_deseadas if col in df.columns]
                    if columnas_presentes:
                        df = df[columnas_presentes]
                        all_tables.append(df)

   
    if all_tables:
        final_df = pd.concat(all_tables, ignore_index=True)
        return final_df
    else:
        return pd.DataFrame(columns=columnas_deseadas)



dataframes = []
 
for index, url in enumerate(dataall['urlstoscrape']):
    print(index)
    try:
        temdf = pdfplumber_to_dataframe(url)
        if not temdf.empty:  
            temdf['Acreditacion'] = dataall['Acreditacion'][index]
            temdf['laboratoryname']=dataall['Laboratory Name'][index]
            dataframes.append(temdf)
    except Exception as e:
        print(f"Error procesando {url}: {e}")





col_extra = "Acreditacion"  
col_extra2="laboratoryname"
result = []

for df in dataframes:

    subset = df.iloc[:, :7].copy()
    

    subset[col_extra] = df[col_extra]
    subset[col_extra2]=df[col_extra2]
    
    result.append(subset)

concatdf = pd.concat(result, ignore_index=True)


concatdf=concatdf[['I', 'II', 'III', 'IV', 'V', 'VI', 'VII','Acreditacion','laboratoryname']].applymap(lambda x: x.replace('\n', ' ') if isinstance(x, str) else x)

driver.get('https://www.google.com/maps/')
uniquenames=concatdf['laboratoryname'].unique().tolist()
uniquenames=pd.DataFrame(uniquenames,columns=['laboratoryname'])
uniquenames['Address']=None
uniquenames['Phone']=None
uniquenames['website']=None


for index, name in enumerate(uniquenames['laboratoryname']):    
    googleinputsearch=driver.find_element(By.XPATH,'//*[@id="searchboxinput"]')
    googleinputsearch.clear()
    time.sleep(1)
    googleinputsearch.send_keys(name)
    time.sleep(1)
    googleinputsearch.send_keys(Keys.ENTER)
    time.sleep(5)
    soup = BeautifulSoup(driver.page_source, 'html.parser')
    try:
        address=soup.find(attrs={"data-item-id": "address"}).text.strip().replace('\ue0c8', '')
    except AttributeError:
        address=None
    try:
        phone=soup.find(attrs={"data-item-id": re.compile(r"phone")}).text.strip()
        phone=phone[1:]
    except (AttributeError,TypeError):
        phone=None
    try:
        website=soup.find(attrs={"data-item-id": "authority"}).text.strip().replace('\ue80b', '')
    except AttributeError:
        website=None
    
    uniquenames['Address'][index] = address
    uniquenames['Phone'][index] =  phone
    uniquenames['website'][index] =  website
    print(name,address,phone)

finaldf=pd.merge(concatdf,uniquenames,on='laboratoryname',how='left')

finaldf.to_excel(documentname+'.xlsx', index=False)


