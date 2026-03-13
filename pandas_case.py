import os
import glob
import pandas as pd
import numpy as np
from datetime import datetime


folder_path = r"D:\гузель\аналитик\Pandas\case\Входящие"
files = glob.glob(os.path.join(folder_path, "*.csv"))
dataframes = []

if files:
    for file_path in files:
        df = pd.read_csv(file_path, sep=';', encoding='cp1251')
        dataframes.append(df)
    
input_data = pd.concat(dataframes, ignore_index=True)
input_data.columns = [col.strip().replace(' ', '_') for col in input_data.columns]
input_data = input_data.fillna('')

   
target_doc_types = ["СчФктр", "УпдДоп", "УпдСчфДоп", "ЭДОНакл"]
input_data_by_number = {}
    
for _, row in input_data.iterrows():
        if row['Тип_документа'] in target_doc_types:
            number = str(row['Номер']).strip()
            if number not in input_data_by_number:
                input_data_by_number[number] = []
            input_data_by_number[number].append(row.to_dict()) 
   
    
folder_path_apteka = r"D:\гузель\аналитик\Pandas\case\Аптеки\csv\correct"
files_apteka = glob.glob(os.path.join(folder_path_apteka, "*.csv"))
    
for file_path_apteka in files_apteka:
        apteka = pd.read_csv(file_path_apteka, sep=';', encoding='cp1251')
        
        
        new_col = ['Номер счет-фактуры', 'Сумма счет-фактуры', 'Дата счет-фактуры', 'Сравнение дат']
        for col in new_col:
            apteka[col] = ''
        
        apteka['Номер накладной'] = np.where(apteka['Поставщик'] == 'ЕАПТЕКА', apteka['Номер накладной'].astype(str) + '/15', apteka['Номер накладной'].astype(str))
        
        
        for idx, row in apteka.iterrows():
            current_number = str(row['Номер накладной']).strip()
            if current_number in input_data_by_number:
                found_record = input_data_by_number[current_number][0]
                
                apteka.at[idx, 'Номер счет-фактуры'] = str(found_record.get('Номер', ''))
                apteka.at[idx, 'Сумма счет-фактуры'] = found_record.get('Сумма', '')

                raw_date = found_record.get('Дата', '')
                date_obj = datetime.strptime(str(raw_date), '%d.%m.%y')
                apteka.at[idx, 'Дата счет-фактуры'] = date_obj.strftime('%d.%m.%Y')
    
               
                
                
               
        
        new_order = [
                '№ п/п', 'Штрих-код партии', 'Наименование товара', 'Поставщик',
                'Дата приходного документа', 'Номер приходного документа',
                'Дата накладной', 'Номер накладной', 'Номер счет-фактуры',
                'Сумма счет-фактуры', 'Кол-во',
                'Сумма в закупочных ценах без НДС', 'Ставка НДС поставщика',
                'Сумма НДС', 'Сумма в закупочных ценах с НДС', 
                'Дата счет-фактуры', 'Сравнение дат'
            ]
        apteka = apteka[new_order]
        mask = apteka['Дата счет-фактуры'] == apteka['Дата накладной']
        apteka.loc[mask, 'Сравнение дат'] = ''
        apteka.loc[~mask, 'Сравнение дат'] = 'Не совпадает!'
        
        folder_path_result = r"D:\гузель\аналитик\Pandas\case"
        today_date = datetime.now().strftime("%Y-%m-%d")
        result_folder = os.path.join(folder_path_result, "Результат", today_date)
        os.makedirs(result_folder, exist_ok=True)
        
        base_name = os.path.splitext(os.path.basename(file_path_apteka))[0]
        output_filename = f"{base_name} - результат.xlsx"
        output_path = os.path.join(result_folder, output_filename)
        apteka.to_excel(output_path, index=False)
        
        print(f"Обработан файл: {file_path_apteka}")
        print(f"Сохранен результат: {output_path}")
        print(f"Найдено соответствий: {len(apteka[apteka['Номер счет-фактуры'].notna()])} из {len(apteka)}")
        print("-" * 50)


    
