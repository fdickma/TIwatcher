from bs4 import BeautifulSoup
import xlsxwriter
import os
import time
import argparse
import pandas as pd
from datetime import datetime
from pathlib import Path

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import codecs

def leading_zero(number):
    if str(number)[0]=="0":
        return str(number)[1]

filedate = datetime.today().strftime('%Y-%m-%d')
home = str(Path.home())
curr_path = os.path.dirname(os.path.realpath(__file__))
work_path = ''

parser = argparse.ArgumentParser()
parser.add_argument(
    '-d', '--dir', nargs='?', default=curr_path, type=str, help='Set directory')
parser.add_argument(
    '-o', '--home', help='Set to home directory', action='store_true')
args = parser.parse_args()

if args.dir:
    if os.path.exists(os.path.dirname(args.dir)):
        work_path = curr_path

if args.home:
    if os.path.exists(os.path.dirname(home)):
        work_path = home

if len(work_path) < 1:
    work_path = curr_path

html_file = work_path + '/ti_data_' + filedate + '.html'
xlsx_file = work_path + '/ti_data_' + filedate + '.xlsx'
base_file = work_path + '/ti_data.xlsx'

ti_data = pd.read_excel(base_file, date_format=str)
ti_check = ti_data.loc[:, 'Datum'].astype('datetime64[ns]').dt.strftime('%d.%m.%Y').copy()
#ti_data.loc[:, 'Datum'] = pd.to_datetime(ti_data.loc[:, 'Datum'], dayfirst=True, format="%d.%m.%Y").dt.strftime('%d.%m.%Y')
print(ti_data['Datum'])
#prev_max_date = ti_data['Datum'].astype('datetime64[ns]').max().date()
prev_max_date = ti_check.astype('datetime64[ns]').max().date()
prev_max_date_str = datetime.strftime(prev_max_date, '%d.%m.%Y')
ti_backup = ti_data[ti_data['Datum'] == str(prev_max_date_str)].copy()
ti_data = ti_data.drop(ti_data[ti_data['Datum'] == str(prev_max_date_str)].index)
ti_data = ti_data.reset_index(drop=True)
print(prev_max_date)
print(prev_max_date_str)
print("Existierende Einträge:", len(ti_data))
# print(ti_data)

# exit(0)

service = Service()
options = webdriver.ChromeOptions()
options.add_argument("--headless=new")
options.add_argument("--avoid-stats")
driver = webdriver.Chrome(service=service, options=options)

driver.get("https://fachportal.gematik.de/ti-status")
WebDriverWait(driver, 20)
time.sleep(5)
#print(driver.page_source)
h = driver.page_source

searchTarget="b_ti-status__incident-data-app"

soup = BeautifulSoup(h, 'html.parser')

with open(html_file, "w") as file:
    file.write(str(h))

spans = soup.find_all('div', {'class' : searchTarget})

target_section = soup.find('div', string=searchTarget)
#print(target_section)

lines = [span.get_text() for span in spans]
for line in lines:
    text = line.split("Betroffene Applikationen: ", 1)
    timestamp = text[1].split("Zeitraum:", 1)
    if len(timestamp[0].strip()) < 2:
        timestamp[0] = "Sonstige"
    line_date = datetime.strptime(timestamp[1][0:10], '%d.%m.%Y').date()
    #print(timestamp[1][0:10])
    if line_date >= prev_max_date:
        ti_data.loc[len(ti_data)] = [timestamp[0].strip(), timestamp[1][0:10], \
                            int(leading_zero(timestamp[1][3:5])), int(timestamp[1][6:10])]
        # ti_data.index = ti_data.index + 1
        # ti_data = ti_data.sort_index()

if len(ti_data) > 0:
    print(len(ti_data))
    ti_data.to_excel(xlsx_file, index=False)
    ti_data.to_excel(base_file, index=False)
