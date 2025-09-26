from operator import index

import pandas as pd
import os
from pathlib import Path
import shutil
from zipfile import ZipFile
import xlrd
from openpyxl import load_workbook

# Для тех файлов, что выгружены из 1С:УПП
os.remove('tempo.xlsx')
file_report = r"D:\Буринтех 2025\412 Основные средства\регистры учета\1 этап\дебет 08 кредит 60.xlsx"
tmp_folder = '/tmp/convert_wrong_excel/'
os.makedirs(tmp_folder, exist_ok=True)

# Распаковываем excel как zip в нашу временную папку
with ZipFile(file_report) as excel_container:
    excel_container.extractall(tmp_folder)

# Переименовываем файл с неверным названием
wrong_file_path = os.path.join(tmp_folder, 'xl', 'SharedStrings.xml')
correct_file_path = os.path.join(tmp_folder, 'xl', 'sharedStrings.xml')
os.rename(wrong_file_path, correct_file_path)

# Запаковываем excel обратно в zip и переименовываем в исходный файл
shutil.make_archive('yourfile', 'zip', tmp_folder)
os.rename('yourfile.zip', 'tempo.xlsx')


dfr = pd.read_excel('tempo.xlsx')
dfr = dfr.dropna(axis=1, how='all')
dfr = dfr.dropna(axis=0, how='all')
dfr.drop(dfr.index[-3:], inplace=True)
dfr.drop(dfr.index[:3], inplace=True)


dfr.to_excel(file_report, sheet_name="Имя", index=False)
print(dfr.info())
